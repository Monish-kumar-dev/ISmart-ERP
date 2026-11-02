using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmSCGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SWNew = new SWOTCommonNew();
        Blayer BL = new Blayer();
        ReportDocument RptOut = new ReportDocument();
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";

        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable DtData1, DtData2, DtDataPO, DtPOcheck, DtData7;
        DataTable DtData3, DtData8;
        Double fweight = 0.00;
        DataRow DRow4 = null;
        DataRow DRow5 = null;
        DataRow DRow6 = null;
        DataRow DRow7 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        DataTable DtAllocatePO = new DataTable();
        DataRow DRow1, DRow3, DRowPO;
        bool Flag = true;
    
        public FrmSCGrn()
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

        private void FrmSCGrn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Subcontractor GRN");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGridColor(GrdSCGrn);
                SW.SWGridColor(GrdDc);
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWRowHeaderNo(GrdSCGrn);
                SW.SWRowHeaderNo(GrdDc);

                SW.SWRowHeaderNo(GrdPODetails);
                SW.SWGridColor(GrdPODetails);

                DtData5.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
                DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
                DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ShearingDcNo", typeof(string)));

                DtData6.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PType", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ShearingDcNo", typeof(string)));

                DtData4.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData4.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));

                GrdSCGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;
                DTP3.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");

                DtData1 = new DataTable();
                DtData1.Columns.Add("SCGrnNo", typeof(String));
                DtData1.Columns.Add("JobCardNo", typeof(String));
                DtData1.Columns.Add("RetItemCode", typeof(String));
                DtData1.Columns.Add("DcNo", typeof(String));
                DtData1.Columns.Add("DcDate", typeof(String));
                DtData1.Columns.Add("IssueCode", typeof(String));
                DtData1.Columns.Add("IssueName", typeof(String));
                DtData1.Columns.Add("DcQuantity", typeof(String));
                DtData1.Columns.Add("UOM", typeof(String));
                DtData1.Columns.Add("PendingQty", typeof(String));
                DtData1.Columns.Add("RecQty", typeof(String));
                DtData1.Columns.Add("ExpQuantity", typeof(String));
                DtData1.Columns.Add("SINo", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                DtData1.Columns.Add("WithOutProcess", typeof(String));
                DtData1.Columns.Add("Scrap", typeof(String));
                DtData1.Columns.Add("ShortageQty", typeof(String));

                DtData2 = new DataTable();
                DtData2.Columns.Add("SCGrnNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("JobCardDate", typeof(String));
                DtData2.Columns.Add("SINo", typeof(int));
                DtData2.Columns.Add("RowNo", typeof(int));
                DtData2.Columns.Add("IssueItemCode", typeof(String));
                DtData2.Columns.Add("ReturnItemCode", typeof(String));
                DtData2.Columns.Add("DcNo", typeof(String));
                DtData2.Columns.Add("JobCardQty", typeof(String));

                DtDataPO = new DataTable();
                DtDataPO.Columns.Add("SCGrnNo", typeof(String));
                DtDataPO.Columns.Add("PoNo", typeof(String));
                DtDataPO.Columns.Add("WithOutProcess", typeof(String));
                DtDataPO.Columns.Add("JobCardNo", typeof(String));
                DtDataPO.Columns.Add("RetItemCode", typeof(String));
                DtDataPO.Columns.Add("PendingQty", typeof(double));
                DtDataPO.Columns.Add("POQty", typeof(double));
                DtDataPO.Columns.Add("SlNo", typeof(int));
                DtDataPO.Columns.Add("RowNo", typeof(int));

                DtData8 = new DataTable();
                DtData8.Columns.Add("JobCardNo", typeof(String));
                DtData8.Columns.Add("MGrnno", typeof(String));
                DtData8.Columns.Add("Mitemcode", typeof(String));
                DtData8.Columns.Add("FGItemCode", typeof(String));
                DtData8.Columns.Add("QTY", typeof(String));
                DtData8.Columns.Add("GrnNo", typeof(string));

                DtData7 = new DataTable();
                DtData7.Columns.Add("SCGrnNo", typeof(String));
                DtData7.Columns.Add("JobCardNo", typeof(String));
                //DtData7.Columns.Add("ItemCode", typeof(String));
                DtData7.Columns.Add("ReturnItemCode", typeof(String));
                DtData7.Columns.Add("TrayCode", typeof(String));
                DtData7.Columns.Add("TrayName", typeof(String));
                DtData7.Columns.Add("Qty", typeof(String));
                DtData7.Columns.Add("SINO", typeof(int));
                DtData7.Columns.Add("RowNo", typeof(int));

                DtPOcheck = new DataTable();
                DtPOcheck.Columns.Add(new DataColumn("PONO", typeof(string)));
                DtPOcheck.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtPOcheck.Columns.Add(new DataColumn("DcQty", typeof(double)));

                TxtLocationCode.Focus();
                TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                //DataSet DS = new DataSet();
                //DS = BL.Storessettingscreen("SelectTray", "");
                //int row = DS.Tables[0].Rows.Count;
                //if (row > 0)
                //{
                //    if (Convert.ToString(DS.Tables[0].Rows[0]["ScdcTrayApplicable"]) == "Yes")
                //    {
                //        GrdSCGrn.Columns[27].Visible = true;

                //    }
                //    else
                //    {
                //        GrdSCGrn.Columns[27].Visible = false;

                //    }
                //}
                //else
                //{
                //    GrdSCGrn.Columns[27].Visible = false;
                //}
                CodeGen();
                CmbGrnType.Text = "General";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal()
        {
            double totalPen = 0.00, totalRec = 0.00, TotalQty = 0.00;
            for (int i = 0; i < GrdDc.RowCount - 1; i++)
            {
                double TotPendQty = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                totalPen = totalPen + TotPendQty;
                TxtPndQty.Text = totalPen.ToString();
                double TotRecQty = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                totalRec = totalRec + TotRecQty;
                TxtRecQty.Text = totalRec.ToString();
            }
            TotalQty = totalPen - totalRec;
            TxtTotQty.Text = TotalQty.ToString();
        }

        private void FillGrid()
        {
            
            DataSet DS = new DataSet();
            DS = BL.SelectSCGrn(TxtSGrnNo.Text, "FillGrid", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSSubContCode.Text, TxtSItemCode.Text);

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SCGrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
            //    }
            //}
        }


        private void FillGet()
        {

            DataSet DS = new DataSet();
            DS = BL.SelectSCGrn(TxtSGrnNo.Text, "Get", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSSubContCode.Text, TxtSItemCode.Text);

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SCGrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {

            DataSet DS = new DataSet();
            DS = BL.SelectSCGrn(MdlAuto.StrAccYear, "ShowFill","","","","","","","");
            //GrdOperation.DataSource = DS.Tables[0];

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }


        }

        private void FrmSCGrn_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
                else if (StrAction == "Delete")
                {
                    Type = "Delete";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SCGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSCGrnNo.Text = "SCGR" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtSCGrnDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                if (SW.SWValidateDate(Convert.ToDateTime(TxtSCGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtSCGrnDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }

                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                txtGateInwardNo.Focus();

            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SCGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSCGrnNo.Text = "SCGR" + Convert.ToString(String.Format("{0:D5}", _intIncNo));

            }
        }
        private bool InnerChecking()
        {
            bool ChkInnerGrid = true;
            for (int i = 0; i <= GrdSCGrn.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                {

                    var Results = from row in DtData5.AsEnumerable()
                                  where ((row.Field<string>("ItemCode") == Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value)))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                         ChkInnerGrid = true;
                    }
                    else
                    {
                         MessageBox.Show("Inner Grid Should not empty");
                         ChkInnerGrid = false;
                         return ChkInnerGrid;
                    }

                }
            }
            return ChkInnerGrid;
        }

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add("SCGrnNo", typeof(String));
            DtData.Columns.Add("JobCardNo", typeof(String));
            DtData.Columns.Add("RetItemCode", typeof(String));
            DtData.Columns.Add("RetItemName", typeof(String));
            DtData.Columns.Add("LayoutNo", typeof(String));
            DtData.Columns.Add("PndQuantity", typeof(String));
            DtData.Columns.Add("DCQty", typeof(String));
            DtData.Columns.Add("RecQuantity", typeof(String));
            DtData.Columns.Add("Uom", typeof(String));
            DtData.Columns.Add("PurchaseUom", typeof(String));
            DtData.Columns.Add("ConversionQty", typeof(String));
            DtData.Columns.Add("Remarks", typeof(String));
            DtData.Columns.Add("SINo", typeof(int));
            DtData.Columns.Add("Length", typeof(String));
            DtData.Columns.Add("Width", typeof(String));
            DtData.Columns.Add("Thickness", typeof(String));
            DtData.Columns.Add("Density", typeof(String));
            DtData.Columns.Add("Weight", typeof(String));
            DtData.Columns.Add("DCNo", typeof(String));
            DtData.Columns.Add("ShortageQty", typeof(String));
            DtData.Columns.Add("WithOutProcess", typeof(String));
            DtData.Columns.Add("ExciseQty", typeof(String));
            DtData.Columns.Add("ReceivedWeight", typeof(String));
            DtData.Columns.Add("GRNNO", typeof(String));
            DtData.Columns.Add("opno", typeof(String));
            DtData.Columns.Add("ShearingDcNo", typeof(String));
            DtData.Columns.Add("Shearingdcdate", typeof(String));
            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SCGrnNo"] = com.ToString();
                DRow["DCNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["DesMemoNo"].Value);
                DRow["WithOutProcess"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value);
                DRow["JobCardNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["JobcardNo"].Value);
                DRow["RetItemCode"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                DRow["RetItemName"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemName"].Value);
                DRow["LayoutNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["LayOutNo"].Value);
                DRow["PndQuantity"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                DRow["DCQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                DRow["RecQuantity"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                DRow["ShortageQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ShotQty"].Value);
                if (Convert.ToString(GrdSCGrn.Rows[i].Cells["ExciseQty"].Value) == "")
                {
                    DRow["ExciseQty"] = "0.00";
                }
                else{

                    DRow["ExciseQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ExciseQty"].Value);
                }
                DRow["ReceivedWeight"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ReceivedWeight"].Value);

                DRow["Uom"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Uom"].Value);
                DRow["PurchaseUom"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["PurchaseUom"].Value);
                DRow["ConversionQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["PurchaseNorms"].Value);
                DRow["Length"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Length"].Value);
                DRow["Width"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Width1"].Value);
                DRow["Thickness"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ThickNess"].Value);
                DRow["Density"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Density"].Value);
                DRow["Weight"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Weight"].Value);
                DRow["Remarks"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Remarks"].Value);
                DRow["GRNNO"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["GRNNO"].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DRow["opno"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["OPNO"].Value);
                DRow["ShearingDcNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ShearingDcNo"].Value);
                DRow["Shearingdcdate"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["Shearingdcdate"].Value);                   
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //if (CmbGrnType.Text == "NPD")
            //{
            //    for (int i = 0; i < GrdDc.RowCount - 1; i++)
            //    {
            //        if (Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value) > 0)
            //        {

            //            //String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
            //            DRow1 = DtData1.NewRow();
            //            DRow1["SCGrnNo"] = Convert.ToString(com);
            //            DRow1["JobCardNo"] = txtJobCardNo.Text;
            //            DRow1["RetItemCode"] = txtReturnItemCode.Text;
            //            DRow1["DcNo"] = Convert.ToString(GrdDc.Rows[i].Cells[0].Value);
            //            if (Convert.ToString(GrdDc.Rows[i].Cells[1].Value) != "")
            //            {
            //                DRow1["DcDate"] = (Convert.ToString(GrdDc.Rows[i].Cells[1].Value).ToString()).Substring(0, 10);
            //            }
            //            else
            //            {
            //                DRow1["DcDate"] = Convert.ToString(GrdDc.Rows[i].Cells[1].Value);
            //            }
            //            DRow1["IssueCode"] = Convert.ToString(GrdDc.Rows[i].Cells[2].Value);
            //            DRow1["IssueName"] = Convert.ToString(GrdDc.Rows[i].Cells[3].Value);
            //            DRow1["DcQuantity"] = Convert.ToDouble(GrdDc.Rows[i].Cells[4].Value);
            //            DRow1["UOM"] = Convert.ToString(GrdDc.Rows[i].Cells[5].Value);
            //            DRow1["PendingQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
            //            DRow1["RecQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
            //            DRow1["ExpQuantity"] = Convert.ToDouble(GrdDc.Rows[i].Cells[8].Value);
            //            DRow1["SINo"] = Convert.ToInt32(i + 1);
            //            DRow1["RowNo"] = Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex);
            //            DRow1["WithOutProcess"] = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
            //            DRow1["Scrap"] = Convert.ToDouble(GrdDc.Rows[i].Cells[9].Value);
            //            DtData1.Rows.Add(DRow1);
            //            DtAllocate1 = DtData1;
            //        }

            //    }
            //}
            DtAllocate1 = DtData1;
            DtAllocate3 = DtData2;
            DtAllocate5 = DtData5;
            DtAllocate6 = DtData6;
            DtAllocate8 = DtData8;
            DtAllocate7 = DtData7;
           DtInsert = BL.SCGrn(Convert.ToString(TxtLocationCode.Text + "" + TxtSCGrnNo.Text + "/" + TxtAccYear.Text), TxtSCGrnDate.Text, TxtAccYear.Text, _intIncNo, TxtSCCode.Text, TxtSCName.Text, TxtSCDcNo.Text, TxtSCDcDate.Text,
           TxtBillNo.Text, TxtBillDate.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), Type, DtAllocate, DtAllocate1, TxtLocationCode.Text, TxtDCType.Text, DtAllocate3,
           txtGateInwardNo.Text, txtGateInwardDate.Text, DtAllocatePO, CmbGrnType.Text, DtAllocate5, TxtShearingDcNo.Text, DtAllocate6, DtAllocate8, DtAllocate7);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Grn No : " + _intIncNo + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep1 = new FrmRptView("Reports//SubGrn.rpt", ("({Tbl_SCGrnHd.SCGrnNo} = '") + com + "')", "Bt", "", "", 0, "");
                    frmrep1.Show();
                }

                if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Subcontractor GRN", "", "", ""))
                {
                    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        LoadReport();
                    }
                }


                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData5.Rows.Clear();
                DtData6.Rows.Clear();
                DtData8.Rows.Clear();
                DtData7.Rows.Clear();
                GrdDc.Rows.Clear();
                GrdSCGrn.Rows.Clear();
                DtDataPO.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Subcontractor GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                CmbGrnType.Text = "General";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                TxtLocationCode.Focus();
                GrdTray1.Rows.Clear();
                //ChkTray.Checked = false;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "GateInward":
                        //String MM = "Select Distinct * from (select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where  (a.VendorType='SubContractor' or a.VType='SubContractor')   and a.LocationCode='" + TxtLocationCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' union all select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where  a.VendorType in('Both') and Vtype in('SubContractor') and a.LocationCode='" + TxtLocationCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "') as a where 1=1";
                        // SW.SWComSearch(MM , "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                        SWNew.SWComSearch("USPS_StoreCallsearch", "Gateinward", "GateInward", TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrAccYearNew, "", "", "", "", "", "", "");
                        break;

                    case "SCGrn":
                       // SW.SWComSearch("select SCGrnNo,SubContCode,SubContName from Tbl_SCGrnHd where AccYear='" + MdlAuto.StrAccYear + "'", "SCGrn", "SCGrnNo", "SubContCode", this, "where", "Goods Receipt No", "Subcontractor Code", "desc", "SubContName", "Subcontractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        string str2 = "select distinct a.SCGrnNo,a.SCGrnDate from Tbl_SCGrnHd a,Tbl_SCGrndt b where a.SCGrnNo=b.SCGrnNo and a.AccYear='" + MdlAuto.StrAccYear + "'   and a.SCGrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        
                        if (TxtSSubContCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.SubContCode=" + "'" + TxtSSubContCode.Text + "'";
                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.RetItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "SCGrn", "a.SCGrnNo", "a.SCGrnDate", this, "where", "SCGrn No", "SCGrn Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SubContGrn":
                        
                        string str3 = "select distinct a.SubContCode,a.SubContName from Tbl_SCGrnHd a,Tbl_SCGrndt b where a.SCGrnNo=b.SCGrnNo and a.AccYear='" + MdlAuto.StrAccYear + "'   and a.SCGrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        
                        if (TxtSGrnNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.SCGrnNo=" + "'" + TxtSGrnNo.Text + "'";

                        }
                        if (TxtSItemCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.RetItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        SW.SWComSearch(str3, "SubContGrn", "a.SubContCode", "a.SubContName", this, "where", "SubCont Code", "SubCont Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SubConItemCode":
                        // SW.SWComSearch("select SCGrnNo,SubContCode,SubContName from Tbl_SCGrnHd where AccYear='" + MdlAuto.StrAccYear + "'", "SCGrn", "SCGrnNo", "SubContCode", this, "where", "Goods Receipt No", "Subcontractor Code", "desc", "SubContName", "Subcontractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        string str4 = "select distinct b.RetItemCode,b.RetItemName,c.CustomerPartNo from Tbl_SCGrnHd a,Tbl_SCGrndt b,ViwItemAllDetails c where a.SCGrnNo=b.SCGrnNo and b.RetItemCode=c.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "'   and a.SCGrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSGrnNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.SCGrnNo=" + "'" + TxtSGrnNo.Text + "'";

                        }
                        if (TxtSSubContCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.SubContCode=" + "'" + TxtSSubContCode.Text + "'";
                        }
                        SW.SWComSearch(str4, "SubConItemCode", "b.RetItemCode", "b.RetItemName", this, "where", "Return Item Code", "Return Item Name", "Desc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PendingPO":
                        //string sqlpo = "select *  from (select a.SubContPoNo,a.SubContPoDate,sum(b.RetQuantity)POQty  from Tbl_SCDcHd a,Tbl_SCDcDt b where a.DesMemoNo=b.DesMemoNo and b.JobCardNo='" + txtJobCardNo1.Text + "' and b.JobCardNo not in(select distinct JobCardNo  from Tbl_JobCardScPoDetails) group by a.SubContPoNo,a.SubContPoDate ) as a";
                        //SW.SWComSearch(sqlpo, "PendingPO", "a.SubContPoNo", "SubContPoDate", this, "", "PO No", "PO Date", "Asc", "a.POQty", "PO Qty", "", "", "", "", "", "", "", "", "", 0, "");
                        string sqlpo = "select *  from (select a.PONo,b.PODt,a.Qty  from Tbl_ScpoDt a, Tbl_SCPOHd b where a.PONo=b.PONo and  b.SCCode='" + TxtSCCode.Text + "' and a.ItemCode='" + Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) + "' )as a ";
                        SW.SWComSearch(sqlpo, "PendingPO", "a.PONo", "PODt", this, "", "PO No", "PO Date", "desc", "a.Qty", "PO Qty", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SubContractor":
                        SW.SWComSearch("select distinct SubContCode,SubContName from ViwScDcDetails where LocationCode='" + TxtLocationCode.Text + "'", "SubContractor", "SubContCode", "SubContName", this, "where", "Subcontractor Code", "Subcontractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RetItem":
                        string sql = " select * from (select  a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM from ViwScDcDetails a,ViwSCGRNPnd b where  b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode Group by a.RetItemCode,a.RetItemName,b.UOM ) as a";
                        SW.SWComSearch(sql, "RetItem", "a.RetItemCode", "a.RetItemName", this, "", "RetItem Code", "RetItem Name", "Desc", "a.RetQuantity", "Qty", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "retitemcode":
                        String retitemcodegrid = Convert.ToString(GrdSCGrn.CurrentRow.Cells[4].Value);
                        SWNew.SWComSearch("USPS_StoreCallsearch", "retitemcode", "retitemcode", TxtSCCode.Text, txtGateInwardNo.Text, TxtLocationCode.Text, retitemcodegrid, "", "", "", "", "");
                        break;

                    case "JobCardNo":

                        if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
                        {

                            //if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                            //{
                            //    //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from ViwScDcDetails a,ViwSCGRNPnd b,ViwItemDetails c where  b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.itemCode  and b.DesMemoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where a.RetItemCode in (Select Distinct ItemCode From Tbl_SupGateInward where Flag='SubContractor' and InwardNo='" + txtGateInwardNo.Text + "') ";
                            //    //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from ViwScDcDetails a,ViwSCGRNPnd b,ViwItemDetails c where a.LocationCode='"+ TxtLocationCode.Text +"' and  b.SubContCode='" + TxtSCCode.Text + "' and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.itemCode  and b.DesMemoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where 1=1 ";
                            //    sql = "select * from (select distinct a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.ExpQty)as RetQuantity,a.UOM,c.CustomerPartNo,b.issueitemcode from  ViwSCGRNPnd a,ViwItemAllDetails c ,ViwSCDCGRNDCPnd b where   a.SubContCode=b.SubContCode and a.JobCardNo=b.JobCardNo and a.DesMemoNo=b.DesMemoNo and a.LocationCode='" + TxtLocationCode.Text + "' and  a.SubContCode='" + TxtSCCode.Text + "'and a.RetItemCode=c.itemCode   Group by a.RetItemCode,a.RetItemName,a.UOM,a.JobCardNo,c.CustomerPartNo,b.issueitemcode) as a  where 1=1 ";
                            //    SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "a.issueitemcode", "IssueItemName", "", 0, "");

                            //}
                            //else if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "Rework Item")
                            //{
                            //    //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from Tbl_SCDcDt a,ViwScGrnReworkPnd b,ViwItemDetails c where b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.ItemCode Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where a.RetItemCode in (Select Distinct ItemCode From Tbl_SupGateInward where Flag='SubContractor' and InwardNo='" + txtGateInwardNo.Text + "') ";
                            //    sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from Tbl_SCDcDt a,ViwScGrnReworkPnd b,ViwItemAllDetails c where b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.ItemCode Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a where 1=1";
                            //    SW.SWComSearch(sql, "JobCardNo", "a.DesMemoNo", "a.JobCardNo", this, "Where", "DC No", "JobCard No", "Desc", "a.RetItemCode", "ReturnItem Code", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", 0, "");
                            //}
                            //else
                            //{
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process")
                                {
                                    //sql = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from Tbl_ScStock a,ViwItemDetails b where a.ItemCode=b.ItemCode and a.ScCode='" + TxtSCCode.Text + "' and a.Dcno not in (select distinct DesMemoNo  from Tbl_Scdchd  where DCType='Subcontractor Item')  Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a";
                                    //sql = "select  a.JobCardNo,a.RetItemCode, a.RetItemName,a.RetQuantity,a.UOM,a.CustomerPartNo from viwNpdscpnd a where 1=1 and a.SubContCode='" + TxtSCCode.Text + "'and a.LocationCode='" + TxtLocationCode.Text + "'";
                                    // SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo","A.DesMemoNo","DesMemo No" ,"", 0, "");
                                    //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                    SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNNPDJOBCARD", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                                }
                            //}
                            //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "", "JobCardNo", "RetItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        }
                        else if (CmbGrnType.Text == "Discrete")
                        {
                            string sql1= "";
                              //string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                            string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                              if (Sch == "1")
                              {
                                  if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process")
                                  {
                                      //sql1 = "select distinct a.JobCardNo,a.RetItemCode,b.ItemName,a.RetQuantity,a.UOM,b.CustomerPartNo from SCgrnPndTool a, ViwItemAllDetails b where a.RetItemCode=b.ItemCode and   a.SubContCode='" + TxtSCCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'";
                                      SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNDESCRETEJOBCARD", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                                  }
                                  else if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "WithOut Process")
                                  {
                                      //sql1 = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from Tbl_ScStock a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.ScCode='" + TxtSCCode.Text + "' and a.Dcno not in (select distinct DesMemoNo  from Tbl_Scdchd  where DCType='Subcontractor Item') and a.DcNo in (SELECT  PoNo FROM Tbl_SupGateInward where InwardNo='" + txtGateInwardNo.Text + "') Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a where 1=1 And RetQuantity>0";
                                      SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNDESCRETENEW1JOBCARD", "JobCardNo", TxtSCCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "", "");
                                      //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                  }

                              }
                              else
                              {
                                  //sql1 = "select distinct a.JobCardNo,a.RetItemCode,b.ItemName,a.RetQuantity,a.UOM,b.CustomerPartNo from SCgrnPndToolMB a, ViwItemAllDetails b where a.RetItemCode=b.ItemCode and   a.SubContCode='" + TxtSCCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'";
                                  SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNDESCRETENEW2JOBCARD", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, "", "", "", "", "", "", "");
                              }
                            //sql = "select  a.JobCardNo,a.RetItemCode, a.RetItemName,a.RetQuantity,a.UOM,a.CustomerPartNo from viwNpdscpnd a where 1=1 and a.SubContCode='" + TxtSCCode.Text + "'and a.LocationCode='" + TxtLocationCode.Text + "'";
                           //   SW.SWComSearch(sql1, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "b.ItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                 
                        }
                        else
                        {
                            //DataSet DS = new DataSet();
                            //DS = BL.SelectSCGrn(txtGateInwardNo.Text, "SelectDcNo", "", "", "", "", "", "", "");

                            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                            {
                                //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from ViwScDcDetails a,ViwSCGRNPnd b,ViwItemDetails c where  b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.itemCode  and b.DesMemoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where a.RetItemCode in (Select Distinct ItemCode From Tbl_SupGateInward where Flag='SubContractor' and InwardNo='" + txtGateInwardNo.Text + "') ";
                                //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from ViwScDcDetails a,ViwSCGRNPnd b,ViwItemDetails c where a.LocationCode='"+ TxtLocationCode.Text +"' and  b.SubContCode='" + TxtSCCode.Text + "' and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.itemCode  and b.DesMemoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where 1=1 ";
                                //   sql = "select * from (select distinct a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.ExpQty)as RetQuantity,a.UOM,c.CustomerPartNo,b.issueitemcode from  ViwSCGRNPnd a,ViwItemAllDetails c ,ViwSCDCGRNDCPnd b where   a.SubContCode=b.SubContCode and a.JobCardNo=b.JobCardNo and a.DesMemoNo=b.DesMemoNo and a.LocationCode='" + TxtLocationCode.Text + "' and  a.SubContCode='" + TxtSCCode.Text + "'and a.RetItemCode=c.itemCode   Group by a.RetItemCode,a.RetItemName,a.UOM,a.JobCardNo,c.CustomerPartNo,b.issueitemcode) as a  where 1=1 ";
                                //sql = "select a.JobCardNo,a.RetItemCode,a.RetItemName,a.RetQuantity,a.UOM,b.CustomerPartNo,a.issueitemcode from ViwScPnd a, ViwItemAllDetails b where a.RetItemCode=b.ItemCode and   a.SubContCode='" + TxtSCCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'";

                                //sql = " select * from (select distinct a.JobCardNo,a.RetItemCode,a.RetItemName,sum(a.RetQuantity) as RetQuantity,a.UOM,b.CustomerPartNo from ViwScPnd a(nolock), ViwItemAllDetails b (nolock) where a.RetItemCode=b.ItemCode and a.DesMemoNo in (SELECT  PoNo FROM Tbl_SupGateInward (nolock) where InwardNo='" + txtGateInwardNo.Text + "'and Itemcode=a.RetItemCode) and  a.SubContCode='" + TxtSCCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "' group  by a.JobCardNo,a.RetItemCode,a.RetItemName,a.UOM,b.CustomerPartNo) as a where 1=1";
                                //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                if (MdlAuto.CompanyName == "Umaa Engineers")
                                {
                                    SWNew.SWComSearch("USPS_StoreCallsearchSCGRN", "SCGRNDESCRETEWITHJOBCARD", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "");
                                }
                                else if (MdlAuto.CompanyName == "CKB")
                                {
                                    SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNDESCRETEWITHJOBCARDCKB", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "");
                                }
                                else
                                {
                                    SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNDESCRETEWITHJOBCARD", "JobCardNo", TxtSCCode.Text, TxtLocationCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "");
                                }
                            }
                            else if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "Rework Item")
                            {
                                //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from Tbl_SCDcDt a,ViwScGrnReworkPnd b,ViwItemDetails c where b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.ItemCode Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a  where a.RetItemCode in (Select Distinct ItemCode From Tbl_SupGateInward where Flag='SubContractor' and InwardNo='" + txtGateInwardNo.Text + "') ";
                                //sql = "select * from (select a.DesMemoNo,a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from Tbl_SCDcDt a,ViwScGrnReworkPnd b,ViwItemAllDetails c where b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.RetItemCode=b.RetItemCode and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.ItemCode Group by a.DesMemoNo,a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a where 1=1";
                                //sql = "select * from (select a.JobCardNo,a.RetItemCode,a.RetItemName,SUM(b.RetQuantity)as RetQuantity,b.UOM,c.CustomerPartNo from Tbl_SCDcDt a,ViwScGrnReworkPnd b,ViwItemAllDetails c where b.SubContCode='" + TxtSCCode.Text + "'and b.DesMemoNo=a.DesMemoNo and a.DesMemoNo in (SELECT  PoNo FROM Tbl_SupGateInward where InwardNo='" + txtGateInwardNo.Text + "') and a.RetItemCode=b.RetItemCode  and a.JobCardNo=b.JobCardNo and a.RetItemCode=c.ItemCode Group by a.RetItemCode,a.RetItemName,b.UOM,a.JobCardNo,c.CustomerPartNo) as a where 1=1";
                                //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                SWNew.SWComSearch("USPS_StoreCallsearchNew1", "SCGRNREWORKJOBCARD", "JobCardNo", TxtSCCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "", "");
                            }
                            else if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "Scrap")
                            {
                                //sql = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from Tbl_ScStock a,ViwItemDetails b where a.ItemCode=b.ItemCode and a.ScCode='" + TxtSCCode.Text + "' and a.Dcno not in (select distinct DesMemoNo  from Tbl_Scdchd  where DCType='Subcontractor Item')  Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a";
                                ////SHARMI
                                //*
                               //sql = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from Tbl_ScStock a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.ScCode='" + TxtSCCode.Text + "' and a.Dcno not in (select distinct DesMemoNo  from Tbl_Scdchd  where DCType='Subcontractor Item') and a.DcNo in (SELECT  PoNo FROM Tbl_SupGateInward where InwardNo='" + txtGateInwardNo.Text + "') Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a where 1=1 And RetQuantity>0";

                                //sql = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from tbl_scscrapstock a left join ViwItemAllDetails b on a.ItemCode=b.ItemCode where  a.ScCode='" + TxtSCCode.Text + "' and a.DcNo in (SELECT  PoNo FROM Tbl_SupGateInward where InwardNo='" + txtGateInwardNo.Text + "') Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a where 1=1";
                                // SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo","A.DesMemoNo","DesMemo No" ,"", 0, "");
                                //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNSCRAPJOBCARD", "JobCardNo", TxtSCCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "", "");
                            }
                            else
                            {
                                //sql = "select * from (select a.JobCardNo,a.ItemCode as RetItemCode,b.ItemName as RetItemName,SUM(a.Qty)as RetQuantity,b.UOM,b.CustomerPartNo from Tbl_ScStock a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.ScCode='" + TxtSCCode.Text + "' and a.Dcno not in (select distinct DesMemoNo  from Tbl_Scdchd  where DCType='Subcontractor Item') and a.DcNo in (SELECT  PoNo FROM Tbl_SupGateInward where InwardNo='" + txtGateInwardNo.Text + "') Group by a.ItemCode,b.ItemName,b.UOM,a.JobCardNo,b.CustomerPartNo) as a where 1=1 And RetQuantity>0";
                                //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "Where", "JobCard No", "ReturnItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                                 SWNew.SWComSearch("USPS_StoreCallsearch", "SCGRNCOMMONJOBCARD", "JobCardNo", TxtSCCode.Text, txtGateInwardNo.Text, "", "", "", "", "", "", "");
                            }
                            //SW.SWComSearch(sql, "JobCardNo", "a.JobCardNo", "a.RetItemCode", this, "", "JobCardNo", "RetItem Code", "Desc", "a.RetItemName", "ReturnItem Name", "a.RetQuantity", "DC Pending Qty", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        }
                        break;

                    case "Item":
                        sql = "select a.ItemCode,a.ItemName,a.RetQuantity,a.UOM,b.CustomerPartNo,a.LayoutNo,a.DesMemoNo from ViwShSCGRNPnd a,ViwItemAllDetails b,Tbl_ScStock c where a.ItemCode=b.ItemCode and a.DesMemoNo=c.DcNo and a.ItemCode=c.ItemCode and c.Qty>0 and a.SubContCode='" + TxtSCCode.Text + "'  and a.LocationCode='" + TxtLocationCode.Text + "' and a.DesMemoNo in (SELECT  PoNo FROM Tbl_SupGateInward (nolock) where InwardNo='" + txtGateInwardNo.Text + "') ";
                        SW.SWComSearch(sql, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.RetQuantity", "Return Qty", "a.Uom", "Uom", "b.CustomerPartNo", "Customer PartNo", "a.LayoutNo", "LayoutNo", "a.DesMemoNo", " ShearingDcNo", "", 0, "");
                        break;
                    case "Item1":
                        sql = "select a.ItemCode,a.ItemName,a.RetQuantity,a.UOM,b.CustomerPartNo,a.LayoutNo,a.DesMemoNo from ViwLSSCGRNPnd a,ViwItemAllDetails b,Tbl_ScStock c where a.ItemCode=b.ItemCode and a.DesMemoNo=c.DcNo and a.ItemCode=c.ItemCode and c.Qty>0 and a.SubContCode='" + TxtSCCode.Text + "'  and a.LocationCode='" + TxtLocationCode.Text + "' and a.DesMemoNo in (SELECT  PoNo FROM Tbl_SupGateInward (nolock) where InwardNo='" + txtGateInwardNo.Text + "') ";
                        SW.SWComSearch(sql, "Item1", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.RetQuantity", "Return Qty", "a.Uom", "Uom", "b.CustomerPartNo", "Customer PartNo", "a.LayoutNo", "LayoutNo", "a.DesMemoNo", " ShearingDcNo", "", 0, "");
                        break;
                    case "warehouseItem":
                        sql = "select a.ItemCode,a.ItemName,a.RetQuantity,a.UOM,b.CustomerPartNo from ViwWHSCGRNPnd a,ViwItemAllDetails b,Tbl_ScStock c where a.ItemCode=b.ItemCode and a.DesMemoNo=c.DcNo and a.ItemCode=c.ItemCode and c.Qty>0 and a.SubContCode='" + TxtSCCode.Text + "' and a.DesMemoNo='" + TxtShearingDcNo.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'";
                            SW.SWComSearch(sql, "warehouseItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.RetQuantity", "Return Qty", "a.Uom", "Uom", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        break;

                    case "ShearingDcNO":

                        if (CmbGrnType.Text == "Shearing")
                        {
                            sql = "select a.DesMemoNo,a.DesMemoDate,a.ItemCode,a.ItemName,b.CustomerPartNo,a.LayoutNo from ViwShSCGRNPnd a,ViwItemAllDetails b,Tbl_ScStock c where a.ItemCode=b.ItemCode and a.DesMemoNo=c.DcNo and a.ItemCode=c.ItemCode and c.Qty>0 and a.SubContCode='" + TxtSCCode.Text + "' and a.DesMemoNo in (SELECT  PoNo FROM Tbl_SupGateInward (nolock) where InwardNo='" + txtGateInwardNo.Text + "') ";
                            SW.SWComSearch(sql, "ShearingDcNO", "a.DesMemoNo", "a.DesMemoDate", this, "Where", "Dc No", "Dc Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "a.LayoutNo", "LayoutNo", "", "", "", 0, "");
                        }
                        else
                        {
                            sql = "select a.DesMemoNo,a.DesMemoDate,a.ItemCode,a.ItemName,b.CustomerPartNo from ViwWHSCGRNPnd a,ViwItemAllDetails b,Tbl_ScStock c where a.ItemCode=b.ItemCode and a.DesMemoNo=c.DcNo and a.ItemCode=c.ItemCode and c.Qty>0 and a.SubContCode='" + TxtSCCode.Text + "'";
                            SW.SWComSearch(sql, "WarehouseDcNO", "a.DesMemoNo", "a.DesMemoDate", this, "Where", "Dc No", "Dc Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InnerItem":
                        SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd ", "InnerItem", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ScrapCode":
                      //  SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' and (Standard='" + TxtStandard.Text + "' and Grade='" + txtGrade.Text + "' or Sp1='" + TxtThickness.Text + "') ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");

                      SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "Tray":
                        SW.SWComSearch("select a.ItemCode ,b.itemname  from Tbl_SCTrayStock    as a,Tbl_ItemHd as b where a.itemcode=b.itemcode and a.qty>0  and a.ScCode='" + TxtSCCode.Text + "' ", "Tray", "a.ItemCode", "b.itemname", this, "Where", "Tray Code", "Tray Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "InnerItemFG":
                        SW.SWComSearch("select distinct  a.RetItemCode,a.RetItemName,b.UOM,b.CustomerPartNo from tbl_Flowprocessdt A,Tbl_ItemHd b where a.Itemcode=b.ItemCode", "InnerItemFG", "a.RetItemCode", "a.RetItemName", this, "Where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "DcNo":
                        if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
                        {
                            SW.SWComSearch("select DesMemoNo,DesMemoDate,IssueItemCode,IssueItemName,IssueQuantity,Uom  from ViwScDcNO where JobCardNo='" + txtJobCardNo.Text + "' and RetItemCode='" + txtReturnItemCode.Text + "' ", "DcNo", "DesMemoNo", "DesMemoDate", this, "Where", " Dc No", "Dc Date", "Desc", "IssueItemCode", "Issue Item Code", "IssueItemName", "Issue Item Name", "IssueQuantity", "Issue Quantity", "Uom", "Uom", "", "", "", 0, "");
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
                    case "ScrapCode":
                        TxtScrapCode.Text = FrmView.listvar;
                        TxtScrapItemName.Text = FrmView.ListSubVar;
                        break;
                    case "Tray":

                        if (SW.SWGridCheckReapted(GrdTray1, FrmView.listvar, 0))
                        {
                            int RowCounts = GrdTray1.RowCount;
                            GrdTray1.Rows.Add();
                            GrdTray1.Rows[RowCounts - 1].Cells["TrayCode"].Value = FrmView.listvar;
                            GrdTray1.Rows[RowCounts- 1].Cells["TrayName"].Value = FrmView.ListSubVar;
                            GrdTray1.Rows[RowCounts - 1].Cells["Quantity"].Value = "1";
                            //GrdDespatch.CurrentRow.Cells["RetQty"].Selected = true;
                            //GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["RetQty"];
                        }
                        else
                        {
                            MessageBox.Show("Tray Code Is Already Exists", SW.strCompanyName);
                        }

                        break;
                    case "SCGrn":
                        TxtSGrnNo.Text = FrmView.listvar;
                        break;
                    case "SubContGrn":
                        TxtSSubContCode.Text = FrmView.listvar;
                        break;
                    case "ShearingDcNO":
                        TxtShearingDcNo.Text = FrmView.listvar;
                        TxtShearingDcDate.Text = FrmView.ListSubVar;
                        break;

                    case "WarehouseDcNO":
                        TxtShearingDcNo.Text = FrmView.listvar;
                        TxtShearingDcDate.Text = FrmView.ListSubVar;
                        break;
                    case "SubConItemCode":
                        TxtSItemCode.Text = FrmView.listvar;
                        break;

                    case "InnerItem":
                        int RowCount = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount)
                        {
                           
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);

                                DataTable Dt1 = new DataTable();

                                Dt1 = BL.SelectDcCheck("DC");
                                int row = Dt1.Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {

                                        if (Convert.ToString(Dt1.Rows[i]["DcCheck"]) == "0")
                                        {

                                            if (Convert.ToString(BomPart) != "")
                                            {
                                                MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                                return;
                                            }
                                        }
                                    }
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                               // GrdIssueItem.Rows[RowCount - 1].Cells[8].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 0))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdIssueItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells[4].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "PartCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells[5].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "PartCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells[6].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "PartCode", FrmView.listvar);
                               // GrdIssueItem.CurrentRow.Cells[8].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells[3].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "InnerItemFG":
                        int RowCount2 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmView.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmView.listvar);
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                                // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "GateInward":
                        //checklock(FrmView.listvar);
                        //if (Check(FrmView.listvar) == false)
                        //{
                        //    DataTable dt1 = new DataTable();
                        //    DataTable Dt = new DataTable();
                        //    DataTable FlagDt = new DataTable();

                        //    dt1 = BL.Autolock("SelectSubconGrn", FlagDt, "", FrmView.listvar);
                        //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Subcontractor GRN");
                            //if (flag == "1")
                            //{
                                //string RevisionDate = SW.SWGet_NameTwo("EntryDate", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Subcontractor GRN");
                                //DateTime RevDate = Convert.ToDateTime(RevisionDate);
                                //if (RepeatedCheck(RevDate) == false)
                                //{
                                //    MessageBox.Show("This Inward No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                                //    return;
                                //}
                                //else
                                //{
                                    txtGateInwardNo.Text = FrmView.listvar;
                                    txtGateInwardDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    TxtSCCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                                    TxtSCName.Text = FrmView.ListSubVar1;
                                    TxtSCDcNo.Text = FrmView.ListSubVar2;
                                    if (FrmView.ListSubVar3 == "")
                                    {
                                        TxtSCDcDate.Text = "";
                                    }
                                    else
                                    {
                                        TxtSCDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                                    }
                                    TxtBillNo.Text = FrmView.ListSubVar4;
                                    if (FrmView.ListSubVar5 == "")
                                    {
                                        TxtBillDate.Text = "";
                                    }
                                    else
                                    {
                                        TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                                    }

                                    GrdSCGrn.Rows.Clear();
                               // }

                            //}

                            //else
                            //{

                            //    MessageBox.Show("This Inward No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                            //    return;
                            //}
                        //}
                        //else
                        //{

                        //    txtGateInwardNo.Text = FrmView.listvar;
                        //    txtGateInwardDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        //    TxtSCCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                        //    TxtSCName.Text = FrmView.ListSubVar1;
                        //    TxtSCDcNo.Text = FrmView.ListSubVar2;
                        //    if (FrmView.ListSubVar3 == "")
                        //    {
                        //        TxtSCDcDate.Text = "";
                        //    }
                        //    else
                        //    {
                        //        TxtSCDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                        //    }
                        //    TxtBillNo.Text = FrmView.ListSubVar4;
                        //    if (FrmView.ListSubVar5 == "")
                        //    {
                        //        TxtBillDate.Text = "";
                        //    }
                        //    else
                        //    {
                        //        TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                        //    }

                        //    GrdSCGrn.Rows.Clear();
                        //}
                        break;



                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        txtGateInwardNo.Focus();
                        break;

                    case "SubContractor":
                        TxtSCCode.Text = FrmView.listvar;
                        TxtSCName.Text = FrmView.ListSubVar;
                        GrdDc.Rows.Clear();
                        GrdSCGrn.Rows.Clear();
                        GrdPODetails.Rows.Clear();
                        DtDataPO.Rows.Clear();
                        break;

                    case "JobCardNo":
                        if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
                        {
                            string InwardQty = "";
                            RowCount = GrdSCGrn.RowCount;
                            if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.ListSubVar, FrmView.ListSubVar1, 0, 2, 4))
                                {

                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }

                                    RowCount = GrdSCGrn.RowCount;
                                    GrdSCGrn.Rows.Add();
                                    //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.ListSubVar;
                                    //fweight = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar1;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar4;//FrmView.ListSubVar5
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {

                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;

                                         
                                            //DataSet DS = new DataSet();
                                            //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                            //if (DS.Tables[0].Rows.Count > 0)
                                            //{
                                            //    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                            //}
                                         

                                    }
                                    else
                                    {

                                    }

                                    //   InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmView.ListSubVar1);
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                                }

                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.listvar, FrmView.ListSubVar, 0, 2, 4))
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }
                                    //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.ListSubVar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar1;
                                   
                                    //fweight = Convert.ToDouble(SW.SWGet_NameTwo("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar, "RetItemName", FrmView.ListSubVar1));
                                    GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar4;
                                    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {
                                        String Weight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar);
                                        if (Weight != "")
                                        {
                                            fweight = Convert.ToDouble(Weight);
                                        }
                                        else
                                        {
                                            fweight = 0;
                                        }
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;
                                        //DataSet DS = new DataSet();
                                        //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                        //if (DS.Tables[0].Rows.Count > 0 )
                                        //{
                                        //    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                        //}
                                    }
                                    else
                                    {
                                        //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    }


                                    //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                    //    InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmView.ListSubVar1);
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                                }
                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        else if (CmbGrnType.Text == "Discrete")
                        {

                            string InwardQty = "";
                            RowCount = GrdSCGrn.RowCount;
                            if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.ListSubVar, FrmView.ListSubVar1, 0, 2, 4))
                                {

                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }

                                    RowCount = GrdSCGrn.RowCount;
                                    GrdSCGrn.Rows.Add();
                                    //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.ListSubVar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar1;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar4;//FrmView.ListSubVar5
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {
                                        GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = "1";
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    }
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                                }

                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.listvar, FrmView.ListSubVar, 0, 2, 4))
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }
                                    //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.ListSubVar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar1;
                                    GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar4;
                                    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {
                                        GrdSCGrn.CurrentRow.Cells["Weight"].Value = "1";
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;                                      
                                    }
                                    else
                                    {                                     
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    }
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                                }
                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        else
                        {
                            string InwardQty = "";
                            RowCount = GrdSCGrn.RowCount;
                            if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                //if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "")
                                //{
                                //}
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.ListSubVar, FrmView.ListSubVar1, 0, 2, 4))
                                {

                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }

                                    RowCount = GrdSCGrn.RowCount;
                                    GrdSCGrn.Rows.Add();
                                    //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.ListSubVar;

                                    GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar1;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar4;//FrmView.ListSubVar5
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {
                                        GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                        GrdSCGrn.Rows[RowCount - 1].Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;


                                        //DataSet DS = new DataSet();
                                        //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                        //if (DS.Tables[0].Rows.Count > 0)
                                        //{
                                        //    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                        //}


                                    }


                                    //   InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmView.ListSubVar1);
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                                }

                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmView.listvar, FrmView.ListSubVar, 0, 2, 4))
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                    {
                                        InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                    }
                                    //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmView.listvar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.ListSubVar;
                                    GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar1;

                                    //  fweight = Convert.ToDouble(SW.SWGet_NameTwo("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar, "RetItemName", FrmView.ListSubVar1));
                                    GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar4;
                                    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                    {
                                        GrdSCGrn.CurrentRow.Cells["Weight"].Value = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                        GrdSCGrn.CurrentRow.Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                        GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar2;
                                        //DataSet DS = new DataSet();
                                        //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                        //if (DS.Tables[0].Rows.Count > 0 )
                                        //{
                                        //    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                        //}
                                    }
                                    else
                                    {
                                        //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                        GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar2;
                                    }


                                    //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                    //    InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmView.ListSubVar1);
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                    GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.ListSubVar);
                                    GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                    GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                                }
                                else
                                {
                                    MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        break;

                    case "Item":
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar,FrmView.ListSubVar5, 4,7))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value = FrmView.ListSubVar4;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["ShearingDcNo"].Value = FrmView.ListSubVar5;
                                GrdSCGrn.Rows[RowCount - 1].Cells["Shearingdcdate"].Value =  Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "tbl_scdchd", "DesMemoNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");                               
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                             //   Math.Round(((Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[14].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[15].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[16].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[17].Value)) / 1000000), 3);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"];
                                if (GrdSCGrn.Rows[RowCount - 1].Cells[0].Value.ToString() == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    FillInnerTable(FrmView.listvar, FrmView.ListSubVar4, FrmView.ListSubVar5);
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar5, 4, 7))
                            {
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value = FrmView.ListSubVar4;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value = FrmView.ListSubVar5;
                                GrdSCGrn.CurrentRow.Cells["Shearingdcdate"].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "tbl_scdchd", "DesMemoNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");                               
                                
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["ReceiveQty"];
                                if (GrdSCGrn.CurrentRow.Cells[0].Value.ToString() == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    FillInnerTable(FrmView.listvar, FrmView.ListSubVar4, FrmView.ListSubVar5);
                                }
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Item1":
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar5, 4, 7))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value = FrmView.ListSubVar4;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["ShearingDcNo"].Value = FrmView.ListSubVar5;
                                GrdSCGrn.Rows[RowCount - 1].Cells["Shearingdcdate"].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "tbl_scdchd", "DesMemoNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                                //   Math.Round(((Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[14].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[15].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[16].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[17].Value)) / 1000000), 3);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"];
                                if (GrdSCGrn.Rows[RowCount - 1].Cells[0].Value.ToString() == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    FillInnerTable(FrmView.listvar, FrmView.ListSubVar4, FrmView.ListSubVar5);
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar5, 4, 7))
                            {
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value = FrmView.ListSubVar4;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value = FrmView.ListSubVar5;
                                GrdSCGrn.CurrentRow.Cells["Shearingdcdate"].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "tbl_scdchd", "DesMemoNo", FrmView.ListSubVar5)).ToString("dd/MM/yyyy");

                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["ReceiveQty"];
                                if (GrdSCGrn.CurrentRow.Cells[0].Value.ToString() == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    FillInnerTable(FrmView.listvar, FrmView.ListSubVar4, FrmView.ListSubVar5);
                                }
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "warehouseItem":
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar4, 4, 7))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                                //   Math.Round(((Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[14].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[15].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[16].Value) * Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[17].Value)) / 1000000), 3);
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"];
                    
                            }
                            else
                            {
                                MessageBox.Show("This Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar4, 4, 7))
                            {
                                if (GrdSCGrn.RowCount > 1)
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value != null)
                                    {
                                        InnerDataDelF25(DtData5, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                        InnerDataDelF26(DtData6, "", GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value.ToString());
                                    }
                                }
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Length"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Width1"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["ThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdSCGrn.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdSCGrn.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdSCGrn.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdSCGrn.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["ReceiveQty"];
                     
                            }
                            else
                            {
                                MessageBox.Show("This  ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                        break;


                    case "RetItem":
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdSCGrn, FrmView.listvar, 4))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmView.ListSubVar;

                                GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["ReceiveQty"];

                            }

                            else
                            {
                                MessageBox.Show("This ReturnItem No Already Exists", SW.strCompanyName);

                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSCGrn, FrmView.listvar, 4))
                            {

                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["ReceiveQty"];
                            }
                            else
                            {
                                MessageBox.Show("This ReturnItem No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;




                    case "PendingPO":
                        RowCount = GrdPODetails.RowCount;
                        if ((GrdPODetails.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdPODetails, FrmView.listvar, 0))
                            {
                                RowCount = GrdPODetails.RowCount;
                                GrdPODetails.Rows.Add();
                                GrdPODetails.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdPODetails.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdPODetails.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdPODetails.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdPODetails.CurrentCell = GrdPODetails.Rows[RowCount - 1].Cells[3];

                            }

                            else
                            {
                                MessageBox.Show("This PO No Already Exists", SW.strCompanyName);

                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdPODetails, FrmView.listvar, 0))
                            {

                                GrdPODetails.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdPODetails.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdPODetails.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdPODetails.CurrentRow.Cells[3].Selected = true;
                                GrdPODetails.CurrentCell = GrdPODetails.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("This PO No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "DcNo":
                        RowCount = GrdDc.RowCount;
                        if ((GrdDc.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            // if (SW.SWGridCheckReapted(GrdDc, FrmView.listvar, 0))
                            if (SW.SWGridCheckReaptedTwo(GrdDc, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                RowCount = GrdDc.RowCount;
                                GrdDc.Rows.Add();
                                GrdDc.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdDc.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdDc.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdDc.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdDc.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                GrdDc.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                                //GrdDc.CurrentCell = GrdDc.Rows[RowCount - 1].Cells[3];
                                double Norms = 0.00;
                                if (SW.SWGet_Name("Quantity", "tbl_bomdt", "MaterialCode", FrmView.ListSubVar1) != "")
                                {
                                    Norms = Convert.ToDouble(SW.SWGet_Name("Quantity", "tbl_bomdt", "MaterialCode", FrmView.ListSubVar1));
                                }
                                else
                                {
                                    Norms = 0.00;
                                }
                                double b = Convert.ToDouble(TxtReceivedQty.Text) * Norms;
                                String a = Convert.ToString(b);

                                GrdDc.Rows[RowCount - 1].Cells[6].Value = Convert.ToString(a);
                                GrdDc.Rows[RowCount - 1].Cells[7].Value = Convert.ToString(a);

                            }

                            else
                            {
                                MessageBox.Show("This PO No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdDc, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {

                                GrdDc.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdDc.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdDc.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdDc.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdDc.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                            }
                            else
                            {
                                MessageBox.Show("This PO No Already Exists", SW.strCompanyName);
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
        public void ShowRecords(SWOT_MFG.FrmViewNew FrmVNew)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "retitemcode":
                    //int RowCount = GrdIssueItem.RowCount;
                    GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmViewNew.listvar;
                    GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar;
                    GrdSCGrn.CurrentRow.Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.listvar));
                    break;
                case "JobCardNo":
                    int RowCount = GrdIssueItem.RowCount;
                    if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
                    {
                        string InwardQty = "";
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.ListSubVar, FrmViewNew.ListSubVar1, 0, 2, 4))
                            {

                                if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }

                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;
                                //fweight = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar));
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;//FrmView.ListSubVar5
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {

                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;


                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                    //if (DS.Tables[0].Rows.Count > 0)
                                    //{
                                    //    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                    //}


                                }
                                else
                                {

                                }

                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                            }

                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.listvar, FrmViewNew.ListSubVar, 0, 2, 4))
                            {
                                if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }
                                //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;

                                //fweight = Convert.ToDouble(SW.SWGet_NameTwo("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar, "RetItemName", FrmView.ListSubVar1));
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    String Weight = SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                    if (Weight != "")
                                    {
                                        fweight = Convert.ToDouble(Weight);
                                    }
                                    else
                                    {
                                        fweight = 0;
                                    }
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                    //if (DS.Tables[0].Rows.Count > 0 )
                                    //{
                                    //    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                    //}
                                }
                                else
                                {
                                    //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                }


                                //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                    }
                    else if (CmbGrnType.Text == "Discrete")
                    {

                        string InwardQty = "";
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.ListSubVar, FrmViewNew.ListSubVar1, 0, 2, 4))
                            {

                                if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }

                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;//FrmView.ListSubVar5
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = "1";
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                }
                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                            }

                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.listvar, FrmViewNew.ListSubVar, 0, 2, 4))
                            {
                                if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }
                                //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    GrdSCGrn.CurrentRow.Cells["Weight"].Value = "1";
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                }
                                else
                                {
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                }
                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                    }
                    else
                    {
                        string InwardQty = "";
                        RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "")
                            //{
                            //}
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.ListSubVar, FrmViewNew.ListSubVar1, 0, 2, 4))
                            {

                                if (GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value.ToString(), GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value.ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value).ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }

                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                //GrdSCGrn.Rows[RowCount - 1].Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;

                                GrdSCGrn.Rows[RowCount - 1].Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;//FrmView.ListSubVar5
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    GrdSCGrn.Rows[RowCount - 1].Cells["Weight"].Value = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar));
                                    GrdSCGrn.Rows[RowCount - 1].Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar));
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;


                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                    //if (DS.Tables[0].Rows.Count > 0)
                                    //{
                                    //    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                    //}


                                }


                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.Rows[RowCount - 1].Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["AdvisedQty"];

                            }

                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);

                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdSCGrn, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), FrmViewNew.listvar, FrmViewNew.ListSubVar5, 0, 2, 4))
                            {
                                if (GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value != null)
                                {
                                    InnerDataDelF2(DtData1, GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString(), GrdSCGrn.CurrentRow.Cells["ProcessType"].Value.ToString(), Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                                }
                                //GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value = FrmViewNew.listvar;
                                GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value = FrmViewNew.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells["RetitemName"].Value = FrmViewNew.ListSubVar1;

                                //  fweight = Convert.ToDouble(SW.SWGet_NameTwo("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmView.ListSubVar, "RetItemName", FrmView.ListSubVar1));
                                GrdSCGrn.CurrentRow.Cells["CustPartNo"].Value = FrmViewNew.ListSubVar4;
                                GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    GrdSCGrn.CurrentRow.Cells["Weight"].Value = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar));
                                    GrdSCGrn.CurrentRow.Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar));
                                    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                    //DataSet DS = new DataSet();
                                    //DS = BL.SelectSCGrn(FrmView.ListSubVar, "GetJobcardQty", FrmView.ListSubVar1, TxtSCCode.Text);
                                    //if (DS.Tables[0].Rows.Count > 0 )
                                    //{
                                    //    GrdSCGrn.CurrentRow.Cells["PndQty"].Value = DS.Tables[0].Rows[0]["JobQuantity"].ToString();
                                    //}
                                }
                                else
                                {
                                    //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                    GrdSCGrn.Rows[RowCount - 1].Cells["PndQty"].Value = FrmViewNew.ListSubVar2;
                                }


                                //GrdSCGrn.CurrentRow.Cells["PndQty"].Value = FrmView.ListSubVar3;
                                //InwardQty = SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo", txtGateInwardNo.Text, "Itemcode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = "0.00";
                                GrdSCGrn.CurrentRow.Cells["Uom"].Value = FrmViewNew.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", FrmViewNew.ListSubVar);
                                GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["AdvisedQty"];
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                    }
                    break;

                case "GateInward":

                    txtGateInwardNo.Text = FrmViewNew.listvar;
                    txtGateInwardDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    TxtSCCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmViewNew.listvar);
                    TxtSCName.Text = FrmViewNew.ListSubVar1;
                    TxtSCDcNo.Text = FrmViewNew.ListSubVar2;
                    if (FrmViewNew.ListSubVar3 == "")
                    {
                        TxtSCDcDate.Text = "";
                    }
                    else
                    {
                        TxtSCDcDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar3).ToString("dd/MM/yyyy");
                    }
                    TxtBillNo.Text = FrmViewNew.ListSubVar4;
                    if (FrmViewNew.ListSubVar5 == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar5).ToString("dd/MM/yyyy");
                    }

                    GrdSCGrn.Rows.Clear();
                    //if (CmbGrnType.Text == "General")
                    //{
                    //    DataSet DS = new DataSet();
                       // DS = BL.LoadDCGridData(txtGateInwardNo.Text);
                    //    int row = DS.Tables[0].Rows.Count;
                    //    for (int i = 0; i < row; i++)
                    //    {
                    //        GrdSCGrn.Rows.Add();
                    //        GrdSCGrn.Rows[i].Cells[0].Value = "With Process";
                    //        GrdSCGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["Dcno"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Itemcode"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["InwardQty"].ToString();
                    //        //GrdSCGrn.Rows[i].Cells[8].Value = SW.SWGet_Name("IssueQuantity", "tbl_scdcissue", "DesMemoNo", DS.Tables[0].Rows[i]["Dcno"].ToString());
                    //        GrdSCGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["InwardQty"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["InwardQty"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["ReceivedWeight"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                    //        GrdSCGrn.Rows[i].Cells[26].Value = DS.Tables[0].Rows[i]["OpNo"].ToString();
                    //    }
                    //}
                    if (CmbGrnType.Text == "General")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.LoadScGrnJobcardLoad(TxtLocationCode.Text, txtGateInwardNo.Text, TxtSCCode.Text, "SCGRNDESCRETEWITHJOBCARD");
                        
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {

                                for (int i = 0; i < row; i++)
                                {
                                    //if (Convert.ToDouble(DS.Tables[0].Rows[i]["InwardQty"].ToString()) >= Convert.ToDouble(DS.Tables[0].Rows[i]["RetQuantity"].ToString()))
                                    //{
                                        GrdSCGrn.Rows.Add();
                                        GrdSCGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DcType"].ToString();
                                        //GrdSCGrn.Rows[i].Cells[0].Value = SW.SWGet_Name("SubType", "Tbl_GateInward", "InwardNo", txtGateInwardNo.Text);
                                        GrdSCGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["DesMemoNo"].ToString();
                                        GrdSCGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                        GrdSCGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                                        GrdSCGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                                        GrdSCGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                                        GrdSCGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["RetQuantity"].ToString();
                                        GrdSCGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["InwardQty"].ToString();
                                        GrdSCGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["InwardQty"].ToString();


                                        
                                    if (DS.Tables[0].Rows[i]["DcType"].ToString() == "With Process")
                                        {
                                        //Chandru Tested this weight
                                            Double Weight = 0.0000, Recqtyex=0.00;
                                          String RecqQtyq = DS.Tables[0].Rows[i]["InwardQty"].ToString();
                                          Recqtyex = Convert.ToDouble(RecqQtyq);
                                           
                                        //GrdSCGrn.Rows[i].Cells["Weight"].Value = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString()));
                                        //old one
                                          //  Weight= Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString()));
                                        //new weight


                                          String FLWeight = SW.SWGet_Name("Weight", "Tbl_Flowprocessdt", "RetItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString());

                                          String Itemcode1 = SW.SWGet_Name("ItemCode", "Tbl_Flowprocessdt", "RetItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString());
                                          int Revno = SW.SWGetMaxCode("Tbl_SubOpMap", "RevNo", "", "SubContractCode", TxtSCCode.Text, "");

                                          //String MapWeight = SW.SWGet_NameThree("WeightSQM", "Tbl_SubOpMap", "SubContractCode", TxtSCCode.Text, "ProductCode" + " + '-' + " + "OperationCode", FrmView.ListSubVar1, "Revno", Convert.ToString(Revno - 1));

                                          String MapWeight = SW.SWGet_NameThree("WeightSQM", "Tbl_SubOpMap", "SubContractCode", TxtSCCode.Text, "", "", "Revno", Convert.ToString(Revno - 1));


                                          if (FLWeight == "0.0000" && FLWeight != "" && MapWeight != "")
                                          {
                                              Double we1 = 0.0;
                                              we1 = Convert.ToDouble(MapWeight);
                                              GrdSCGrn.Rows[i].Cells[13].Value = Convert.ToDouble(Recqtyex * we1);

                                          }
                                          else
                                          {
                                              Double we2 = 0.0;
                                              we2 = Convert.ToDouble(FLWeight);
                                              GrdSCGrn.Rows[i].Cells[13].Value = Convert.ToDouble(Recqtyex * we2);
                                          }


                                            GrdSCGrn.Rows[i].Cells[13].Value = Convert.ToDouble(Recqtyex * Weight);
                                            GrdSCGrn.Rows[i].Cells["OPNO"].Value = Convert.ToDouble(SW.SWGet_Name("OPNO", "Tbl_FlowProcessDt", "RetItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString()));
                                            
                                        }
                                        GrdSCGrn.Rows[i].Cells["Uom"].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                                        GrdSCGrn.Rows[i].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString());
                                    }
                                //}
                        }
                    }
                    break;
            }
        }

        private void Innerfill5(DataTable DT1,string Itemcode,string LayoutNo)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData5.Rows[j - 1][0].ToString() == EntryNo) && DtData5.Rows[j - 1][1].ToString() == Itemcode && DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                            {
                                DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                            }
                         j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        private void FillInnerTable(String itemCode,String LayoutNo,string DcNo)
        {
            //DtData5.Rows.Clear();
            //DtData6.Rows.Clear();
            
          //  Innerfill5(DtData5, itemCode, LayoutNo);
            DataSet DS = new DataSet();
            DS = BL.SelectSCGrn(LayoutNo, "SelectAddShearingDt", itemCode, DcNo,txtGateInwardNo.Text ,"","","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["EntryNo"] = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim();
                    DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                    DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    DRow5["MaterialName"] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                    DRow5["UOM"] = DS.Tables[0].Rows[i]["UOM"].ToString();
                    DRow5["ReqQty"] = DS.Tables[0].Rows[i]["ReqQty"].ToString();
                    DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
                    DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
                    DRow5["SLNO"] = DS.Tables[0].Rows[i]["SLNO"].ToString();
                    DRow5["ShearingDcNo"] = DcNo;

                    DtData5.Rows.Add(DRow5);
                }

            }

            //DS = BL.SelectSCGrn(LayoutNo, "SelectAddScrapShearingDt1", itemCode, DcNo,"","","","","");
            //row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    DataRow DRow5 = null;
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        DRow5 = DtData6.NewRow();

            //        DRow5["EntryNo"] = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim();
            //        DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
            //        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
            //        DRow5["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
            //        DRow5["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
            //        DRow5["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
            //        DRow5["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
            //        DRow5["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
            //        DRow5["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
            //        DRow5["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
            //        DRow5["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
            //        DtData6.Rows.Add(DRow5);
            //    }

            //}
        }

        public void DisplayHeaderTable(String SCGrnNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string po = Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value);
                DS = BL.SelectSCGrn(SCGrnNo, "SelectHD","","","","","","","");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = po.Split('/');
                    TxtDCType.Text = DS.Tables[0].Rows[0]["GRNType"].ToString();
                    CmbGrnType.Text = DS.Tables[0].Rows[0]["SCGrnType"].ToString();
                    TxtSCGrnNo.Text = no[0].Substring(no[0].Length - 8, 8);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SCGrnDate"]) == "")
                    {
                        TxtSCGrnDate.Text = "";
                    }
                    else
                    {
                        TxtSCGrnDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SCGrnDate"]).ToString("dd/MM/yyyy"));
                    }

                    txtGateInwardNo.Text = DS.Tables[0].Rows[0]["GateInwardNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["GateInwardNo"]) == "")
                    {
                        txtGateInwardDate.Text = "";
                    }
                    else
                    {
                        txtGateInwardDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["GateInwardDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSCCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    TxtSCName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    TxtSCDcNo.Text = DS.Tables[0].Rows[0]["SCDcNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["SCDcDate"]) == "")
                    {
                        TxtSCDcDate.Text = "";
                    }
                    else
                    {
                        TxtSCDcDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SCDcDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtBillNo.Text = DS.Tables[0].Rows[0]["BillNo"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    if (Convert.ToString(DS.Tables[0].Rows[0]["BillDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["BillDate"]).ToString("dd/MM/yyyy"));
                    }

                    string Time = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"].ToString()).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGrnTime.Text = "";
                    }
                    else
                    {
                        TxtGrnTime.Text = Time;
                    }
                    TxtShearingDcNo.Text = DS.Tables[0].Rows[0]["ShearingDcNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String SCGrnNo)
        {
            try
            {
                GrdSCGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectSCGrn(SCGrnNo, "SelectDt","","","","","","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSCGrn.Rows.Add();
                        GrdSCGrn.Rows[i].Cells["ProcessType"].Value = DS.Tables[0].Rows[i]["WithoutProcess"].ToString();
                        GrdSCGrn.Rows[i].Cells["JobcardNo"].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdSCGrn.Rows[i].Cells["RetitemCode"].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdSCGrn.Rows[i].Cells["RetitemName"].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdSCGrn.Rows[i].Cells["LayoutNo"].Value = DS.Tables[0].Rows[i]["LayOutNo"].ToString();
                        GrdSCGrn.Rows[i].Cells["CustPartNo"].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString());
                        GrdSCGrn.Rows[i].Cells["PndQty"].Value = DS.Tables[0].Rows[i]["PndQuantity"].ToString();
                        GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = DS.Tables[0].Rows[i]["DcQty"].ToString();
                        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = DS.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdSCGrn.Rows[i].Cells["ShotQty"].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();

                        GrdSCGrn.Rows[i].Cells["ExciseQty"].Value = DS.Tables[0].Rows[i]["ExciseQty"].ToString();
                        GrdSCGrn.Rows[i].Cells["ReceivedWeight"].Value = DS.Tables[0].Rows[i]["ReceivedWeight"].ToString();


                        GrdSCGrn.Rows[i].Cells["Uom"].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GrdSCGrn.Rows[i].Cells["PurchaseUom"].Value = DS.Tables[0].Rows[i]["PurchaseUom"].ToString();
                        GrdSCGrn.Rows[i].Cells["PurchaseNorms"].Value = DS.Tables[0].Rows[i]["ConversionQty"].ToString();
                        GrdSCGrn.Rows[i].Cells["Length"].Value = DS.Tables[0].Rows[i]["Length"].ToString();
                        GrdSCGrn.Rows[i].Cells["Width1"].Value = DS.Tables[0].Rows[i]["Width"].ToString();
                        GrdSCGrn.Rows[i].Cells["ThickNess"].Value = DS.Tables[0].Rows[i]["Thickness"].ToString();
                        GrdSCGrn.Rows[i].Cells["Density"].Value = DS.Tables[0].Rows[i]["Density"].ToString();
                        GrdSCGrn.Rows[i].Cells["Weight"].Value = DS.Tables[0].Rows[i]["Weight"].ToString();
                        GrdSCGrn.Rows[i].Cells["Remarks"].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdSCGrn.Rows[i].Cells["GRNNO"].Value = DS.Tables[0].Rows[i]["GRNNO"].ToString();
                        GrdSCGrn.Rows[i].Cells["ShearingDcNo"].Value = DS.Tables[0].Rows[i]["ShearingDcNo"].ToString();
                        GrdSCGrn.Rows[i].Cells["Shearingdcdate"].Value = DS.Tables[0].Rows[i]["Shearingdcdate"].ToString();
                    }
                    
                }
                CalculateTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDCTable(String SCGrnNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.InneSCGrn(SCGrnNo, Type,"","",MdlAuto.StrAccYear,TxtFrom.Text,TxtTo.Text,"","");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayMGRNNOTable(String SCGrnNo, String Type)
        {
            try
            {
                try
                {
                    DtData8 = BL.InneSCGrn(SCGrnNo, "SelectMGrnno", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");

                    int row = DtData8.Rows.Count;

                    if (row > 0)
                    {
                        GrdMGrnno.Rows.Fixed = 1;
                        GrdMGrnno.DataSource = DtData8;
                        SW.SWRowHeaderNoComp(GrdMGrnno);

                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayPOTable(String SCGrnNo, String Type)
        {
            try
            {

                DataTable Dt = new DataTable();
                DataRow DRow = null;
                DtDataPO.Rows.Clear();
                string com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                Dt = BL.InneSCGrn(SCGrnNo, Type,"","","","","","","");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        DRow = DtDataPO.NewRow();
                        DRow["SCGrnNo"] = Dt.Rows[i]["ScGrnNo"].ToString();
                        DRow["PoNo"] = Dt.Rows[i]["PoNo"].ToString();
                        DRow["WithOutProcess"] = Dt.Rows[i]["WithOutProcess"].ToString();
                        DRow["JobCardNo"] = Dt.Rows[i]["JobCardNo"].ToString();
                        DRow["RetItemCode"] = Dt.Rows[i]["RetItemCode"].ToString();
                        DRow["PendingQty"] = Dt.Rows[i]["PendingQty"].ToString();
                        DRow["POQty"] = Dt.Rows[i]["POQty"].ToString();
                        DRow["SlNo"] = Dt.Rows[i]["SlNo"].ToString();
                        DRow["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                        DtDataPO.Rows.Add(DRow);

                    }
                }
                //DtDataPO = BL.InneSCGrn(SCGrnNo, Type);




                //DtDataPO = new DataTable();
                //DtDataPO.Columns.Add("SCGrnNo", typeof(String));
                //DtDataPO.Columns.Add("PoNo", typeof(String));
                //DtDataPO.Columns.Add("WithOutProcess", typeof(String));
                //DtDataPO.Columns.Add("JobCardNo", typeof(String));
                //DtDataPO.Columns.Add("RetItemCode", typeof(String));
                //DtDataPO.Columns.Add("PendingQty", typeof(double));
                //DtDataPO.Columns.Add("POQty", typeof(double));
                //DtDataPO.Columns.Add("SlNo", typeof(int));
                //DtDataPO.Columns.Add("RowNo", typeof(int));


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtSCGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCGrnNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SCGrnHd", "SCGrnNo", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtSCGrnNo.Text = "";
                        TxtSCGrnNo.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSCGrnDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCGrnDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSCGrnDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSCGrnDate.Text != "")
                {
                    if (TxtSCGrnDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSCGrnDate.Text);
                        TxtSCGrnDate.Clear();
                        TxtSCGrnDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSCDcDate_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS6, LblDate, 0);
            //    LblDate.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}            
        }

        private void TxtSCDcDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtSCDcDate);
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

        private void TxtSCDcDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSCDcDate.Text != "")
                {
                    if (TxtSCDcDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSCDcDate.Text);
                        TxtSCDcDate.Clear();
                        TxtSCDcDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("SubContractor DC Date", Convert.ToDateTime(TxtSCGrnDate.Text), Convert.ToDateTime(TxtSCDcDate.Text), "SubContractor GRN Date") == false)
                        {
                            TxtSCDcDate.Text = "";
                            TxtSCDcDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtBillDate, LblDate, 0);
                LblDate.Visible = true;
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

        private void TxtBillDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtBillDate.Text != "")
                {
                    if (TxtBillDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtBillDate.Text);
                        TxtBillDate.Clear();
                        TxtBillDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("SubContractor Bill  Date", Convert.ToDateTime(TxtSCGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "SubContractor GRN Date") == false)
                        {
                            TxtBillDate.Text = "";
                            TxtBillDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSCGrnDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSCDcDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtBillDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
            }
        }

        private void GrdSCGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbGrnType.Text != "")
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "")
                    {
                        MessageBox.Show("Seelct Process Type");
                        return;
                    }
                }
              
                if (CmbGrnType.Text == "Shearing")
                {
                    ////if (TxtShearingDcNo.Text != "")
                    ////{
                        if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                            FrmV.Show(this);
                        }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please Select Shearing Dc No");
                    //}
                }
                if (CmbGrnType.Text == "Laser")
                {
                    ////if (TxtShearingDcNo.Text != "")
                    ////{
                    if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                    {
                        Callsearch("Item1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please Select Shearing Dc No");
                    //}
                }

                if (CmbGrnType.Text == "Warehouse" && Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "WithOut Process" )
                {
                    if (TxtShearingDcNo.Text != "")
                    {
                        if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                        {
                            Callsearch("warehouseItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Select Shearing Dc No");
                    }
                }
                
                if (GrdSCGrn.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                    FrmVNew.Show(this);
                }
                if (CmbGrnType.Text == "General" && CmbGrnType.Text!= "")
                {
                    if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                    {
                        Callsearch("retitemcode");
                        SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                        FrmVNew.Show(this);
                    }
                }

                //if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                //{
                //    Callsearch("RetItem");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                //    FrmV.Show(this);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
                {
                    WeightCalNew();
                    
                }
                if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdSCGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;

                if (CmbGrnType.Text == "Shearing")
                {
                    //WeightCalNew();
                   // ShearingStockcheck();
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        string DcNo = TxtShearingDcNo.Text;
                        string ItemCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                        double StockQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "", ""));
                     
                       GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                    //    if (DcQty > PndQty)
                    //    {
                    //        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > DcQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > StockQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than Stock Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    }
                }
                else
                {
                    //if (Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value))
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);

                        GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                        if (DcQty > PndQty)
                        {
                            MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                            return;
                        }
                        if (RecQty > DcQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ShearingStockcheck()
        {
            DataTable dt = new DataTable();
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataRow DRow1;
            double Qty = 0.00, MovedQty = 0.00, StkQty = 0.00;
            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("PndQty", typeof(double)));
            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = GrdSCGrn.Rows[i].Cells["RetitemCode"].Value;
                DRow1["PndQty"] = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                DTMain.Rows.Add(DRow1);

            }

            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                string DcNo = Convert.ToString(GrdSCGrn.Rows[i].Cells["ShearingDcNo"].Value);
                string ItemCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);

                if (DTMain.Rows.Count > 0)
                {
                    DataTable Dt = new DataTable();
                    if (GrdSCGrn.Rows[i].Cells["RetitemCode"].Value != null)
                    {
                        Dt = BL.SelectSCDc("", "CheckQty", "", GrdSCGrn.Rows[i].Cells["RetitemCode"].Value.ToString(), "", "", "", "", DTMain, DtPOcheck, DtData2);
                        if (Dt.Rows.Count > 0)
                        {
                            StkQty = Convert.ToDouble(Dt.Rows[0]["PndQty"]);
                        }
                    }
                }
                else
                {
                    StkQty = 0.00;
                }
                if (StrAction == "Save")
                {
                    Qty = Convert.ToDouble(SW.SWGet_SumQtyThree("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "1", "1"));
                    //Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_itemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString()));
                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = 0;
                        return;
                    }
                    if (RecQty > DcQty)
                    {
                        MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = 0;
                        return;
                    }
                  

                    if (StkQty > Qty)
                    {
                        MessageBox.Show(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty), SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = 0.00;
                        return;
                    }


                }
                else if (StrAction == "Update")
                {
                    Qty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "", ""));
                   // Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "tbl_itemstock", "Locationcode", TxtLocationCode.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString()));
                    MovedQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("RecQuantity", "Tbl_SCGrnDt", "SCGrnNo", TxtLocationCode.Text + "" + TxtSCGrnNo.Text + '/' + TxtAccYear.Text, "RetItemCode", GrdSCGrn.Rows[i].Cells["RetitemCode"].Value.ToString()));

                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["AdvisedQty"].Value = 0;
                        return;
                    }
                    if (RecQty > DcQty)
                    {
                        MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = 0;
                        return;
                    }
                    if (StkQty > Qty + MovedQty)
                    {
                        MessageBox.Show(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty + MovedQty), SW.strCompanyName);
                        GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value = 0.00;
                        return;
                    }
                }
            }

        }


        private void GrdSCGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
                {
                    WeightCalNew();
                    
                }
                if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                {
                    LblHelp2.Visible = false;
                }



                if (GrdSCGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                SubTotal1();


                if (CmbGrnType.Text == "Shearing")
                {
                    WeightCalNew();
                    //for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    //{
                    //    string DcNo = TxtShearingDcNo.Text;
                    //    string ItemCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                    //    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                    //    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                    //    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                    //    double StockQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "", ""));

                    //    GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                    //    if (DcQty > PndQty)
                    //    {
                    //        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > DcQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > StockQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than Stock Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    //}
                }
                else
                {
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                      
                        if (DcQty > PndQty)
                        {
                            MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                            return;
                        }
                        if (RecQty > DcQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                SubTotal();

                if (GrdDc.CurrentCell.ColumnIndex == 6 || GrdDc.CurrentCell.ColumnIndex == 7 || GrdDc.CurrentCell.ColumnIndex == 8)
                {
                   
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkDcPndQty()
        {

            double DcQty = 0.0000, RecQty = 0.0000, Norms = 0.0000,currentstkqty=0.0000,currentrecqty=0.000;
            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {

                DcQty = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                RecQty = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                Norms=0;
                if (ProcessType == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                {
                    Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value)));
                }
                else
                {
                    Norms = 1;
                }
               
                 
                GrdDc.Rows[i].Cells[8].Value = Math.Round(RecQty * Norms, 4);

                if (RecQty + currentrecqty > DcQty)
                {
                    MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                    GrdDc.Rows[i].Cells[7].Value = "0.0";
                    return;
                }


            }
        }
      
  private void   ChkDcPndQtynew1()
        {
            Flag = true;
            DataTable DS1 ;
            
            double DcQty = 0.0000, RecQty = 0.0000, Norms = 0.0000, currentstkqty = 0.0000, currentrecqty = 0.000, RecQty1=0.000, currqty = 0.000,   NCPB = 1,Matcount=1;
            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
            string DcNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value);
            RecQty1 = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
            String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
            if (ProcessType == "WithOut Process" || ProcessType == "Scrap")
            {
                DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOMWithOut ProcessOK", DtData1, txtGateInwardNo.Text);
            }
            else if (ProcessType == "Rework Item")
            {
                DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "Rework Item1", DtData1, "");
            }
            else
            {
                DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOM", DtData1, "");

            }
                   //    DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOM", DtData1);
                        int row1 = DS1.Rows.Count;
                        int MatcountFlg = 1;
                          //  DS = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(),ProcessType, DtData1);
                        for (int k = 0; k < row1; k++)
                        {
                            if (Matcount != Convert.ToDouble(DS1.Rows[k]["flag"].ToString()))
                            {
                                currentstkqty = 0.0000; currentrecqty = 0.000; RecQty1 = 0.000; currqty = 0.000;
                            }
                            RecQty1 = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                            if (RecQty1 > 0)
                            {
                                for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
                                {
                                    if (Convert.ToString(GrdDc.Rows[i].Cells[2].Value) == DS1.Rows[k]["MaterialCode"].ToString())
                                    {
                                        MatcountFlg = 2;
                                        RecQty = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                                        Norms = 0;
                                        if (ProcessType == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                        {
                                            Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS1.Rows[k]["MaterialCode"].ToString()));
                                            if (Norms == 0)
                                            {

                                                Norms = Convert.ToDouble(DS1.Rows[k]["Quantity"].ToString());
                                            }
                                            string RetItemCode = SW.SWGetTblFld("RetItemCode", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value));
                                            string partCode = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", RetItemCode);
                                            NCPB = Convert.ToDouble(DS1.Rows[k]["NCPB"].ToString());
                                           // NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", partCode, "MaterialCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value), "", ""));
                                            if (NCPB == 0)
                                            {
                                                NCPB = 1;
                                            }
                                        }
                                        else
                                        {
                                            Norms = 1;
                                        }
                                        DcQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Qty", "Tbl_ScStock", "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "ItemCode", DS1.Rows[k]["MaterialCode"].ToString()));
                                        if (DcQty == 0)
                                        {
                                            DcQty = Convert.ToDouble(SW.SWGet_SumQty("Qty", "Tbl_ScStock", "ItemCode", DS1.Rows[k]["MaterialCode"].ToString()));
                                        }
                                        DcQty = DcQty + Convert.ToDouble(SW.SWGet_SumQtyThree("ExpQuantity", "Tbl_SCGrnDc", "SCGrnNo", SCGrnNo, "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "issuecode", DS1.Rows[k]["MaterialCode"].ToString()));
                                       // Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS1.Rows[k]["MaterialCode"].ToString()));
                                        DataTable DT1 = DtData1;
                                        int j = 0;
                                        j = DT1.Rows.Count;
                                        if ((j > 0))
                                        {
                                            while ((j > 0))
                                            {

                                                String JobCardNo = txtReturnItemName.Text;
                                                String RetItemCode = txtReturnItemCode.Text;
                                                String RECEIVEDQTY = TxtReceivedQty.Text;
                                                if ((DtData1.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode) && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() == ProcessType) && (Convert.ToInt16(DtData1.Rows[j - 1]["RowNo"]) == i) && (DtData1.Rows[j - 1]["RecQty"].ToString() == RECEIVEDQTY))
                                                {
                                                    DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                                                    goto tt;
                                                }
                                                if ((DtData1.Rows[j - 1]["WithOutProcess"].ToString() != "Scrap") && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() != "WithOut Process"))
                                                {
                                                    if ((DtData1.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() != "Scrap") && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() != "WithOut Process") && (Convert.ToInt16(DtData1.Rows[j - 1]["RowNo"]) == i) && (DtData1.Rows[j - 1]["IssueCode"].ToString() == DS1.Rows[k]["MaterialCode"].ToString()))
                                                    {
                                                        // currentstkqty = currentstkqty + Convert.ToDouble(DtData1.Rows[j - 1]["ExpQuantity"]);
                                                        currentrecqty = currentrecqty + Convert.ToDouble(DtData1.Rows[j - 1]["RecQty"]);

                                                    }
                                                }

                                                if ((DtData1.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && ((DtData1.Rows[j - 1]["WithOutProcess"].ToString() == "Scrap") || (DtData1.Rows[j - 1]["WithOutProcess"].ToString() == "WithOut Process")) && (Convert.ToInt16(DtData1.Rows[j - 1]["RowNo"]) == i) &&  (DtData1.Rows[j - 1]["IssueCode"].ToString() == DS1.Rows[k]["MaterialCode"].ToString()))
                                                {
                                                    currentstkqty = currentstkqty + Convert.ToDouble(DtData1.Rows[j - 1]["RecQty"]);
                                                }
                                            tt:
                                                j -= 1;
                                            }
                                        }
                                        if (ProcessType == "WithOut Process" || ProcessType == "Scrap")
                                        {
                                            currqty = Math.Round(currqty + RecQty,4);
                                            currentstkqty = Math.Round(currentstkqty + RecQty,4);
                                            GrdDc.Rows[i].Cells[8].Value = RecQty;
                                            // if (currentstkqty  > DcQty)
                                            if (currentstkqty + currentrecqty > DcQty)
                                            {
                                                MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                                //  GrdDc.Rows[i].Cells[7].Value = "0.0";
                                                // GrdDc.Rows[i].Cells[8].Value = "0.00";
                                                Flag = false;
                                                return;
                                            }
                                        }
                                        if (ProcessType != "WithOut Process" && ProcessType != "Scrap" && Convert.ToString(GrdDc.Rows[i].Cells[2].Value) == DS1.Rows[k]["MaterialCode"].ToString())
                                        {
                                            currqty = Math.Round(currqty + RecQty,4);
                                            currentstkqty = Math.Round(currentstkqty + RecQty,4);
                                            GrdDc.Rows[i].Cells[8].Value = RecQty;
                                            // if (currentstkqty  > DcQty)
                                            if (currentstkqty + currentrecqty > DcQty)
                                            {
                                                MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                                //GrdDc.Rows[i].Cells[8].Value = "0.00";
                                                //GrdDc.Rows[i].Cells[7].Value = "0.0";
                                                Flag = false;
                                                return;
                                            }
                                        }
                                        else
                                        {
                                            string RetItemCode = SW.SWGetTblFld("RetItemCode", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value));
                                            string partCode = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", RetItemCode);

                                            currentstkqty = Math.Round(RecQty * Norms, 4);
                                            GrdDc.Rows[i].Cells[8].Value = Math.Round(RecQty * Norms, 4);
                                            if (currentstkqty > (DcQty * NCPB))
                                            {
                                                MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                                //GrdDc.Rows[i].Cells[7].Value = "0.0";
                                                Flag = false;
                                                return;
                                            }
                                        }



                                        /// ********** 20-04-2017 *****/// By Thangarasu

                                        //if (currentstkqty > DcQty)
                                        //{
                                        //    MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                        //    GrdDc.Rows[i].Cells[7].Value = "0.0";
                                        //    return;
                                        //}

                                    }
                                }
                                if (MatcountFlg == 2)
                                {

                                    if (ProcessType == "WithOut Process" || ProcessType == "Scrap")
                                    {

                                        if (RecQty1 != currqty)
                                        {
                                            MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);

                                            Flag = false;
                                            return;
                                        }
                                    }
                                    else
                                    {
                                        if (NCPB > 1)
                                        {

                                            if (RecQty1 != Math.Round(((currqty / Norms) * NCPB), 0))
                                            {
                                                MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                                Flag = false;
                                                return;
                                            }
                                        }
                                        else
                                        {
                                            if (RecQty1 != Math.Round((((currqty) / Norms)), 0))
                                            {
                                                MessageBox.Show("Received Qty Should Not Be Greatere Then Pending Qty", SW.strCompanyName);
                                                Flag = false;
                                                return;
                                            }
                                        }
                                    }

                                }
                                
                            }
                        }

            
           
        }
        private void GrdDc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                SubTotal();

                if (GrdDc.CurrentCell.ColumnIndex == 6 || GrdDc.CurrentCell.ColumnIndex == 7 || GrdDc.CurrentCell.ColumnIndex == 8)
                {
                   
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;

                    if (GrdDc.CurrentCell.ColumnIndex == 7)
                    {
                        GrdDc.CurrentCell = GrdDc[7, GrdDc.CurrentRow.Index + 1];
                    }
                    else
                    {
                        SW.SWGridLastColRowGen(GrdDc, 0, 13);
                    }
                }
                //else if (e.KeyCode == Keys.F2)
                //{
                //    String JobCardNo, RetItemCode, ProcessType;
                //    JobCardNo = txtReturnItemName.Text;
                //    RetItemCode = txtReturnItemCode.Text;
                //    ProcessType = Convert.ToString(GrdDc.CurrentRow.Cells[0].Value);
                //    SW.STRowDelete(GrdDc);
                //    InnerDataDelF2(DtData1, JobCardNo, RetItemCode, ProcessType, Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                //}
                SW.SWRowHeaderNo(GrdDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDcRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDcQty_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnDcOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdDc))
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                    {


                        ChkDcPndQtynew1();
                        if (Flag == false)
                            return;
                       // ChkDcPndQtynew1();

                        InnerDataDel(DtData1);
                        InnerDataDel8(DtData8);
                        if (TxtReceivedQty.Text == "")
                        {
                            TxtReceivedQty.Text = "0";
                        }

                        Double a = 0.0, OpNo = 0, VntQty;
                        int Itemcount = 0;
                        VntQty = Convert.ToDouble(TxtReceivedQty.Text);

                        string FGCode = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemcode", txtReturnItemCode.Text);
                        if (FGCode != "")
                        {
                            OpNo = Convert.ToDouble(SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", txtReturnItemCode.Text));
                        }

                        Itemcount = SW.ChkRecordsOne("Tbl_BomDt", "PartCode", FGCode);

                        string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                        if (ProcessType == "WithOut Process" || ProcessType == "Rework Item")
                        {
                            Itemcount = 1;
                        }

                        //double NCPB = 1;
                        //NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BOMDt", "PartCode", partCode, "MaterialCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", ""));
                        //if (NCPB == 0)
                        //{
                        //    NCPB = 1;
                        //}

                        //double Norms = 0;
                        // if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                        // {
                        //     Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", DS.Tables[0].Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
                        // }
                        // else
                        // {
                        //     Norms = 1;
                        // }

                        
                        //karthi 1305
                        if (Itemcount == 1 || (Itemcount > 1 && OpNo > 10))
                        {
                            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
                            {
                                double NCPB = 1;
                                NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BOMDt", "PartCode", FGCode.ToString(), "MaterialCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value), "", ""));
                                if (NCPB == 0)
                                {
                                    NCPB = 1;
                                }

                                a = a + (Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value) * NCPB);
                            }

                            //if (Convert.ToDouble(VntQty) != a)
                            //{
                            //    MessageBox.Show("Check the Quantity:" + VntQty, SW.strCompanyName);
                            //    return;
                            //}
                        }

                        if (ProcessType == "With Process")
                        {
                            Double Norms = 0;
                            double dGrnQty = 0;
                            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
                            {
                                a = Convert.ToDouble(GrdDc.Rows[i].Cells[8].Value);
                                if (ProcessType == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                {
                                    Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", Convert.ToString(GrdDc.Rows[i].Cells[0].Value), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value)));
                                }
                                double NCPB = 1;
                                NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BOMDt", "PartCode", FGCode.ToString(), "MaterialCode", Convert.ToString(GrdDc.Rows[i].Cells[2].Value), "", ""));
                                if (NCPB == 0)
                                {
                                    NCPB = 1;
                                }
                                dGrnQty =  (Math.Round ((a / Norms),2)*NCPB);
                               
                            }
                            //karthi
                            ////if (Math.Round(Convert.ToDouble(VntQty), 2) != Math.Round((dGrnQty / Norms), 2))
                            ////{
                            ////    MessageBox.Show("Check the Quantity:" + VntQty, SW.strCompanyName);
                            ////    return;
                            ////}
                             
                            //if (Convert.ToDouble(VntQty) != dGrnQty)
                            //{
                            //    MessageBox.Show("Check the Quantity:" + VntQty, SW.strCompanyName);
                            //    return;
                            //}
                        }

                        for (int i = 0; i < GrdDc.RowCount - 1; i++)
                        {
                            if (Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value) > 0)
                            {

                                String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                                DRow1 = DtData1.NewRow();
                                DRow1["SCGrnNo"] = Convert.ToString(com);
                                DRow1["JobCardNo"] = txtJobCardNo.Text;
                                DRow1["RetItemCode"] = txtReturnItemCode.Text;
                                DRow1["DcNo"] = Convert.ToString(GrdDc.Rows[i].Cells[0].Value);
                                if (Convert.ToString(GrdDc.Rows[i].Cells[1].Value) != "")
                                {
                                    DRow1["DcDate"] = (Convert.ToString(GrdDc.Rows[i].Cells[1].Value).ToString()).Substring(0, 10);
                                }
                                else
                                {
                                    DRow1["DcDate"] = Convert.ToString(GrdDc.Rows[i].Cells[1].Value);
                                }
                                DRow1["IssueCode"] = Convert.ToString(GrdDc.Rows[i].Cells[2].Value);
                                DRow1["IssueName"] = Convert.ToString(GrdDc.Rows[i].Cells[3].Value);
                                DRow1["DcQuantity"] = Convert.ToDouble(GrdDc.Rows[i].Cells[4].Value);
                                DRow1["UOM"] = Convert.ToString(GrdDc.Rows[i].Cells[5].Value);
                                DRow1["PendingQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                                DRow1["RecQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                                DRow1["ExpQuantity"] = Convert.ToDouble(GrdDc.Rows[i].Cells[8].Value);
                                DRow1["SINo"] = Convert.ToInt32(i + 1);
                                DRow1["RowNo"] = Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex);
                                DRow1["WithOutProcess"] = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                                DRow1["Scrap"] = Convert.ToDouble(GrdDc.Rows[i].Cells[9].Value);
                                DtData1.Rows.Add(DRow1);
                                DtAllocate1 = DtData1;
                            }

                        }
                        DataTable DT = new DataTable();
                        DT = BL.MGRNselectSubGRN(txtJobCardNo.Text, FGCode, Convert.ToDouble(TxtReceivedQty.Text), TxtLocationCode.Text, TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                        foreach (DataRow dr in DT.Rows)
                        {
                            // if (/* some condition */)
                            DtData8.Rows.Add(dr.ItemArray);
                        }

                        int row = DtData8.Rows.Count;

                        if (row > 0)
                        {
                            GrdMGrnno.Rows.Fixed = 1;
                            GrdMGrnno.DataSource = DtData8;
                            SW.SWRowHeaderNoComp(GrdMGrnno);
                            String JobCardNo = txtJobCardNo.Text;

                            GrdSCGrn.CurrentRow.Cells["GRNNO"].Value = "";
                            for (int i = 0; i < row + 1 - 1; i++)
                            {

                                if (DtData8.Rows[i]["JobCardNo"].ToString() == JobCardNo)
                                {
                                    if (GrdSCGrn.CurrentRow.Cells["GRNNO"].Value == DtData8.Rows[i]["GrnNo"].ToString())
                                    {
                                        GrdSCGrn.CurrentRow.Cells["GRNNO"].Value = DtData8.Rows[i]["GrnNo"].ToString();
                                    }
                                    else
                                    {
                                        GrdSCGrn.CurrentRow.Cells["GRNNO"].Value = GrdSCGrn.CurrentRow.Cells["GRNNO"].Value + DtData8.Rows[i]["GrnNo"].ToString();

                                    }

                                }
                            }

                        }
                        //if (Itemcount > 1 && OpNo == 10)
                        //{
                        //    if (ChkAssQty() == false)
                        //    {
                        //        return;
                        //    }
                        //}

                        MainVisibleStatus("Enable");
                        GrpBox1.Visible = true;
                        GrpBox2.Visible = true;
                        GrpBox3.Visible = true;
                        GrpBoxDc.Visible = false;
                        GrdSCGrn.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        DTP3.Visible = true;
                        LblHelp1.Visible = false;
                        LblHelp2.Visible = false;
                        LblDate.Visible = false;



                    }
                }

                if (CmbGrnType.Text == "General" )//kohila
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process")//kohila
                    {
                        // sharmi
                        if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                        {
                            Double a = 0.0, OpNo = 0, VntQty;
                            String MAterialType = SW.SWGet_NameTwo("GroupCode", "Tbl_SCDcIssue", "DesMemoNo", Convert.ToString(GrdDc.CurrentRow.Cells[0].Value), "JobCardNo", txtJobCardNo.Text);
                            if (MAterialType == "Material")
                            {
                                string FGCode = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemcode", txtReturnItemCode.Text);

                                if (SW.SWGet_NameTwo("Excess", "Tbl_FlowProcessDt", "itemcode", FGCode, "OpNo", "10") != "")
                                {
                                    if (Convert.ToInt16(SW.SWGet_NameTwo("Excess", "Tbl_FlowProcessDt", "itemcode", FGCode, "OpNo", "10")) == 1)
                                    {
                                        GrdSCGrn.CurrentRow.Cells["ExciseQty"].ReadOnly = false;
                                    }
                                }
                                else
                                {
                                    GrdSCGrn.CurrentRow.Cells["ExciseQty"].ReadOnly = true;
                                }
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

        private void BtnDcCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GrpBoxDc.Visible = false;
                GrdDc.Rows.Clear();
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                GrpBox1.BringToFront();
                GrpBox2.BringToFront();
                GrpBox3.BringToFront();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                {

                    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdDc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            Double Recqty =  Convert.ToDouble(DtData1.Rows[inti]["RecQty"].ToString());
                            //Double Roundrecqty = Math.Round(Recqty,2);
                            String Receivedqty1 = Recqty.ToString("0.000");
                            //if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == txtReturnItemCode.Text) & (DtData1.Rows[inti]["JobCardNo"].ToString() == txtJobCardNo.Text) & (Receivedqty1 == TxtReceivedQty.Text) & (DtData1.Rows[inti]["WithOutProcess"].ToString() == ProcessType)))
                            if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == txtReturnItemCode.Text) & (DtData1.Rows[inti]["JobCardNo"].ToString() == txtJobCardNo.Text) & (DtData1.Rows[inti]["WithOutProcess"].ToString() == ProcessType) & (Convert.ToInt16(DtData1.Rows[inti]["RowNo"].ToString()) == Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex))))
                            {
                                GrdDc.Rows.Add();
                                GrdDc.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["DcNo"].ToString();
                                GrdDc.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["DcDate"]).ToString("dd/MM/yyyy");
                                GrdDc.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueCode"].ToString();
                                GrdDc.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["IssueName"].ToString();
                                GrdDc.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["DcQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdDc.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["PendingQty"].ToString();
                                GrdDc.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["RecQty"].ToString();
                                GrdDc.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ExpQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                intr += 1;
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

        private void FillInnerGridNew(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdDc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == txtReturnItemCode.Text)))
                            {
                                GrdDc.Rows.Add();
                                GrdDc.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["DcNo"].ToString();
                                GrdDc.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["DcDate"]).ToString("dd/MM/yyyy");
                                GrdDc.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueCode"].ToString();
                                GrdDc.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["IssueName"].ToString();
                                GrdDc.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["DcQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdDc.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["PendingQty"].ToString();
                                GrdDc.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["RecQty"].ToString();
                                GrdDc.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ExpQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                intr += 1;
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

        private void FillInnerGridPO(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                {

                    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtDataPO")
                    {
                        GrdPODetails.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (((DtDataPO.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtDataPO.Rows[inti]["RetItemCode"].ToString() == txtRetItemCode1.Text) & (DtDataPO.Rows[inti]["JobCardNo"].ToString() == txtJobCardNo1.Text) & (DtDataPO.Rows[inti]["WithOutProcess"].ToString() == ProcessType)))
                            {
                                GrdPODetails.Rows.Add();
                                GrdPODetails.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["PoNo"].ToString();
                                GrdPODetails.Rows[intr].Cells[1].Value = Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", DataTab.Rows[inti]["PoNo"].ToString())).ToString("dd/MM/yyyy");
                                GrdPODetails.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["PendingQty"].ToString();
                                GrdPODetails.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["POQty"].ToString();
                                intr += 1;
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

        private void FillJobCardGrid(DataTable DataTab, string st, string RetCode1, string DcNo1, string IssueCode1)
        {
            try
            {
                // DataTable DtData3 = null;
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData3")
                    {
                        GrdDc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (((DtData3.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData3.Rows[inti]["RetItemCode"].ToString() == RetCode1) & (DtData3.Rows[inti]["DcNo"].ToString() == DcNo1) & (DtData3.Rows[inti]["IssueItemCode"].ToString() == IssueCode1)))
                            {
                                GrdJobCard.Rows.Add();
                                GrdJobCard.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["DcNo"].ToString();
                                GrdJobCard.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdJobCard.Rows[intr].Cells[2].Value = "";
                                GrdJobCard.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["JobCardQty"].ToString();
                                intr += 1;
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                Int32 rowno = Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = txtReturnItemName.Text;
                        String RetItemCode = txtReturnItemCode.Text;
                      //  if ((DtData1.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode) && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() == ProcessType))
                        if (Convert.ToInt32(DtData1.Rows[j - 1]["ROWNO"]) == rowno) 
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDel8(DataTable DT2)
        {
            try
            {
                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                int j = 0;

                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = txtJobCardNo.Text;
                        if (DtData8.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo & DtData8.Rows[j - 1]["QTY"].ToString() == TxtReceivedQty.Text)
                        {
                            DtData8.Rows.Remove(DtData8.Rows[j - 1]);
                        }
                        else if (DtData8.Rows[j - 1]["JobCardNo"].ToString() == "")
                        {
                            DtData8.Rows.Remove(DtData8.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CheckStockData(DataTable DT1)
        {
            try
            {
                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = txtReturnItemName.Text;
                        String RetItemCode = txtReturnItemCode.Text;
                        if ((DtData1.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode) && (DtData1.Rows[j - 1]["WithOutProcess"].ToString() == ProcessType))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void InnerDataDelJobCard1(DataTable DT3)
        {
            try
            {


                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int k = 0;
                k = DT3.Rows.Count;
                if ((k > 0))
                {
                    while ((k > 0))
                    {
                        String JobCardNo = txtReturnItemName.Text;
                        String RetItemCode = txtReturnItemCode.Text;
                        //& (DtData2.Rows[k - 1]["DcNo"].ToString() == Convert.ToString(GrdDc.CurrentRow.Cells[0].Value))
                        if ((DtData2.Rows[k - 1]["SCGrnNo"].ToString() == SCGrnNo) & (DtData2.Rows[k - 1]["ReturnItemCode"].ToString() == txtReturnItemCode.Text)  & (DtData2.Rows[k - 1]["IssueItemCode"].ToString() == Convert.ToString(GrdDc.CurrentRow.Cells[2].Value)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[k - 1]);
                        }
                        k -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelJobCard(DataTable DT3)
        {
            try
            {


                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int k = 0;
                k = DT3.Rows.Count;
                if ((k > 0))
                {
                    while ((k > 0))
                    {
                        String JobCardNo = txtReturnItemName.Text;
                        String RetItemCode = txtReturnItemCode.Text;

                        if ((DtData2.Rows[k - 1]["SCGrnNo"].ToString() == SCGrnNo) & (DtData2.Rows[k - 1]["ReturnItemCode"].ToString() == txtReturnItemCode.Text) & (DtData2.Rows[k - 1]["DcNo"].ToString() == Convert.ToString(GrdDc.CurrentRow.Cells[0].Value)) & (DtData2.Rows[k - 1]["IssueItemCode"].ToString() == Convert.ToString(GrdDc.CurrentRow.Cells[2].Value)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[k - 1]);
                        }
                        k -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerPODataDel(DataTable DT1)
        {
            try
            {
                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = txtJobCardNo1.Text;
                        String RetItemCode = txtRetItemCode1.Text;
                        if ((DtDataPO.Rows[j - 1]["SCGrnNo"].ToString() == SCGrnNo) && (DtDataPO.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo1.Text) && (DtDataPO.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode) && (DtDataPO.Rows[j - 1]["WithOutProcess"].ToString() == ProcessType))
                        {
                            DtDataPO.Rows.Remove(DtDataPO.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String RetItemCode, String ProcessType,Int32 rowno)
        {
            try
            {
                String VntSCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if (Convert.ToInt32(DtData1.Rows[j - 1]["ROWNO"]) == rowno) 
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }

                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_Validated(object sender, EventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
                {
                    WeightCalNew();
                }
                if (CmbGrnType.Text == "Shearing")
                {
                    //for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    //{
                    //    string DcNo = TxtShearingDcNo.Text;
                    //    string ItemCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                    //    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                    //    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                    //    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                    //    double StockQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "", ""));

                    //    GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                    //    if (DcQty > PndQty)
                    //    {
                    //        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > DcQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    //    if (RecQty > StockQty)
                    //    {
                    //        MessageBox.Show("Received Quantity should not be greater than Stock Quantity:", SW.strCompanyName);
                    //        GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                    //        return;
                    //    }
                    //}
                }
                else
                {
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);

                        GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                        if (DcQty > PndQty)
                        {
                            MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                            return;
                        }
                        if (RecQty > DcQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCDcNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtSCDcNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("SCDcNo", "Tbl_SCGrnHd", "SubContCode", TxtSCCode.Text, "AccYear", TxtAccYear.Text, "SCDcNo", TxtSCDcNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This SubContractor DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                            {
                                TxtSCDcNo.Clear();
                                TxtSCDcNo.Focus();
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

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtBillNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtBillNo.Text != "")
                    {
                        String Tmpvar = "";
                        Tmpvar = SW.SWGetTblFld("SCDcNo", "Tbl_SCGrnHd", "SubContCode", TxtSCCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text);
                        if (Tmpvar != "")
                        {
                            if (MessageBox.Show("This Bill No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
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

        private void GrdSCGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSCGrn, 2, 13);

                    if (BtnSubmit.Text == "&Submit" && string.IsNullOrEmpty(Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value)))
                    {

                        int RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdSCGrn.RowCount;
                            GrdSCGrn.Rows.Add();
                            {
                                GrdSCGrn.Rows[RowCount - 1].Cells["ProcessType"].Value = "With Process";
                                GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells["JobcardNo"];
                            }
                        }
                        else
                        {
                            GrdSCGrn.CurrentRow.Cells["ProcessType"].Value = "With Process";
                            GrdSCGrn.CurrentRow.Cells["JobcardNo"].Selected = true;
                            GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells["JobcardNo"];
                        }
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    //if (CmbGrnType.Text != "Shearing")
                    if (CmbGrnType.Text != "")
                    {
                        if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "")
                        {
                            MessageBox.Show("Seelct Process Type");
                            return;
                        }
                    }
                    if (GrdSCGrn.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                        FrmVNew.Show(this);
                    }
                    if (CmbGrnType.Text == "Shearing")
                    {
                        //if (TxtShearingDcNo.Text != "")
                        //{
                            if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                                FrmV.Show(this);
                            }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please Select Shearing Dc No");
                        //}
                    }

                    if (CmbGrnType.Text == "Warehouse" && Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "WithOut Process" )
                    {
                        if (TxtShearingDcNo.Text != "")
                        {
                            if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                            {
                                Callsearch("warehouseItem");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Shearing Dc No");
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    if (GrdSCGrn.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String JobCardNo, RetItemCode, DcNo, ProcessType,LayoutNo;
                            ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                            JobCardNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value);
                            RetItemCode = Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value);
                            DcNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["DesMemoNo"].Value);
                            LayoutNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value);
                            SW.STRowDeleteNew(GrdSCGrn);
                            InnerDataDelF2(DtData1, JobCardNo, RetItemCode, ProcessType, Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex));
                            InnerPODataDelete(DtDataPO, JobCardNo, RetItemCode, ProcessType);
                            InnerDataDelF25(DtData5, JobCardNo, RetItemCode, LayoutNo);
                            InnerDataDelF26(DtData6, JobCardNo, RetItemCode, LayoutNo);
                        }

                    }
                    CalculateTotal();
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCGrn.Rows.Insert(GrdSCGrn.CurrentRow.Index, DataGrid);
                }



                if (CmbGrnType.Text == "Shearing")
                {
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        string DcNo = Convert.ToString(GrdSCGrn.Rows[i].Cells["ShearingDcNo"].Value);
                        string ItemCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                        double StockQty = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScStock", "DcNo", DcNo, "ItemCode", ItemCode, "", ""));

                        GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                        if (DcQty > PndQty)
                        {
                            MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                            return;
                        }
                        if (RecQty > DcQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                        if (RecQty > StockQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than Stock Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {
                        double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["PndQty"].Value);
                        double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);

                        GrdSCGrn.Rows[i].Cells["ShotQty"].Value = Convert.ToDouble(DcQty - RecQty);

                        if (DcQty > PndQty)
                        {
                            MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value = 0;
                            return;
                        }
                        if (RecQty > DcQty)
                        {
                            MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                            GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value = 0;
                            return;
                        }
                    }
                }

                if (GrdSCGrn.CurrentCell.ColumnIndex == 11)
                {
                    DCRef();
                }
                SW.SWRowHeaderNo(GrdSCGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 22)
                {
                    //if (CmbGrnType.Text == "General" || CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
                    //{
                    //    GrpBox1.Visible = false;
                    //    GrpBox2.Visible = false;
                    //    GrpBox3.Visible = false;
                    //    GrpJobCard.Visible = false;
                    //    GrbShearing.Visible = false;
                    //    GBPoDetails.Visible = false;
                    //    GrpBoxDc.Visible = true;
                    //    GrpBoxDc.BringToFront();
                    //    GrpBoxDc.Focus();

                    //    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                    //    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    //    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    //    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["ReceiveQty"].Value);
                    //    string partCode = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", txtReturnItemCode.Text);

                    //    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    //    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //    double dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                    //    double Norms = 0.0000 , NCPB = 1;

                    //    if (ChkInnerData(DtData1, ProcessType, "DtData1", txtReturnItemCode.Text, txtJobCardNo.Text) == true) //&&   (BtnSubmit.Text != "&Submit"))
                    //    {
                    //        FillInnerGrid(DtData1, "DtData1");
                    //    }
                    //    else
                    //    {
                    //        SqlConnection con;
                    //        con = SW.SwotConnection();
                           
                    //        DataTable DS1 = new DataTable();
                    //        DataTable DS = new DataTable();
                    //        GrdDc.Rows.Clear();

                    //        if (ProcessType == "WithOut Process" || ProcessType == "Scrap")
                    //       {
                    //        DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOMWithOut Process", DtData1);
                    //       }
                    //        else if (ProcessType == "Rework Item")
                    //        {
                    //            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "Rework Item1", DtData1);
                    //        }
                    //        else
                    //        {
                    //            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOM", DtData1);

                    //        }
                    //        int row1 = DS1.Rows.Count;
                            
                    //        int z = 0;
                    //        int x = 0;
                    //        for (int j = 0; j < row1; j++)
                    //        {
                    //            dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //            if (dPndQty > 0)
                    //            {
                    //                DS = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), DS1.Rows[j]["MaterialCode"].ToString(), ProcessType, DtData1);
                    //                int row = DS.Rows.Count;
                    //                if (row > 0)
                    //                {
                                         
                                         
                    //                    for (int i = 0; i < row; i++)
                    //                    {
                                          
                    //                        if (dPndQty > 0)
                    //                        {
                    //                            GrdDc.Rows.Add();
                                                
                    //                            GrdDc.Rows[x+z].Cells[0].Value = DS.Rows[i]["DcNo"].ToString();
                    //                            GrdDc.Rows[x + z].Cells[1].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString())).ToString("dd/MM/yyyy");
                    //                            GrdDc.Rows[x + z].Cells[2].Value = DS.Rows[i]["ItemCode"].ToString();
                    //                            GrdDc.Rows[x + z].Cells[3].Value = DS.Rows[i]["IssueItemName"].ToString();
                    //                            GrdDc.Rows[x + z].Cells[4].Value = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Rows[i]["ItemCode"].ToString()));
                    //                            Norms = 0;
                    //                            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    //                            {
                    //                                Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Rows[i]["ItemCode"].ToString()));
                    //                            }
                    //                            else
                    //                            {
                    //                                Norms = 1;
                    //                            }

                    //                            NCPB = Convert.ToDouble(DS1.Rows[j]["NCPB"].ToString());
                                                 
                    //                            if (NCPB == 0)
                    //                            {
                    //                                NCPB = 1;
                    //                            }

                    //                            GrdDc.Rows[x + z].Cells[5].Value = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                                               
                    //                            if ( Math.Round((dPndQty*Norms)/NCPB,4) <= Math.Round(Convert.ToDouble(DS.Rows[i]["Qty"]),4))
                    //                            {
                    //                                GrdDc.Rows[x + z].Cells[6].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                    //                                GrdDc.Rows[x + z].Cells[7].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                    //                                dPndQty = 0;
                    //                            }
                    //                            else
                    //                            {
                    //                                GrdDc.Rows[x + z].Cells[6].Value = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                    //                                GrdDc.Rows[x + z].Cells[7].Value = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                    //                                dPndQty = dPndQty - (Math.Round(((Convert.ToDouble(DS.Rows[i]["Qty"])) / Norms) * NCPB, 4));
                                                  

                    //                            }
                                                 
                    //                            x = x + 1;
                    //                        }
                    //                    }


                    //                    for (int i = 0; i < GrdJobCard.RowCount; i++)
                    //                    {
                    //                        String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                    //                        DRow3 = DtData2.NewRow();
                    //                        DRow3["SCGrnNo"] = Convert.ToString(com);
                    //                        DRow3["JobCardNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[1].Value);
                    //                        DRow3["JobCardDate"] = "";
                    //                        DRow3["SINo"] = Convert.ToInt16(i);
                    //                        DRow3["RowNo"] = Convert.ToInt16(i);
                                           
                    //                        DRow3["IssueItemCode"] = "";
                    //                        DRow3["ReturnItemCode"] = Convert.ToString(txtReturnItemCode.Text);
                    //                        DRow3["DcNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[0].Value);
                    //                        DRow3["JobCardQty"] = Convert.ToDouble(GrdJobCard.Rows[i].Cells[3].Value);


                    //                        DtData2.Rows.Add(DRow3);
                    //                        DtAllocate3 = DtData2;
                    //                    }

                                       
                    //                    InnerDataDelJobCard1(DtData2);
                    //                }
                    //            }
                            
                               

                    //        }
                    //    }
                    //}
                    //else if ( CmbGrnType.Text == "Tool")
                    //{
                    //    GrpBox1.Visible = false;
                    //    GrpBox2.Visible = false;
                    //    GrpBox3.Visible = false;
                    //    GrpJobCard.Visible = false;
                    //    GrbShearing.Visible = false;
                    //    GBPoDetails.Visible = false;
                    //    GrpBoxDc.Visible = true;
                    //    GrpBoxDc.BringToFront();
                    //    GrpBoxDc.Focus();
                        
                    //    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                    //    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    //    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    //    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["ReceiveQty"].Value);
                    //                            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    //    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //    double dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                    //    FillInnerGrid(DtData1, "DtData1");
                      

                        
                    //}
                    //else
                    //{
                    //    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    //    {

                    //        GrpBox1.Visible = false;
                    //        GrpBox2.Visible = false;
                    //        GrpBox3.Visible = false;
                    //        GrbShearing.Visible = true;
                    //        GrpJobCard.Visible = false;
                    //        GBPoDetails.Visible = false;
                    //        GrpBoxDc.Visible = false;
                    //        GrbShearing.BringToFront();
                    //        GrbShearing.Focus();
                    //         TxtShearingItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    //        TxtShearingItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    //        TxtshearWeight.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["Weight"].Value);
                    //        txtLength.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["Length"].Value));
                    //        TxtWidth.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["Width1"].Value));
                    //        TxtThickness.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ThickNess"].Value));
                    //        TxtLayoutNo.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value));
                    //        TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    //        txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                    //        txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                    //        txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                    //                                   String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    //        String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                            

                    //        GrdIssueItem.Rows.Clear();
                    //        TxtComPonent.Clear();
                    //        TxtScrapCode.Clear();
                    //        TxtScrapItemName.Clear();
                    //        TxtScrapWeight.Clear();
                    //        TxtDeviation.Clear();
                    //        TxtTotalWeightShearing.Text = "0.00";
                    //        TxtCutBit.Clear();
                    //        Txtscrap.Clear();
                    //        Txtscrapper.Clear();
                    //        InnerDataCheck(DtData6, "DtData6");
                    //        if (DtData6.Rows.Count >= 1 && Flag == false)
                    //        {
                    //            FillInnerGrid5(DtData6, "DtData6");
                    //            Flag = true;
                    //            WeightTotal();
                    //        }
                    //        InnerDataCheck(DtData5, "DtData1");
                    //        if (DtData5.Rows.Count >= 1 && Flag == false)
                    //        {
                    //            FillInnerGrid5(DtData5, "DtData5");
                    //            Flag = true;
                    //            WeightTotal();
                    //            return;
                    //        }
                    //        else
                    //        {

                    //        }


                    //    }
                    //}
                    DCRef();
                }



                //if (GrdSCGrn.CurrentCell.ColumnIndex == 21 && Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" )
                //{
                //    GrpBox1.Visible = false;
                //    GrpBox2.Visible = false;
                //    GrpBox3.Visible = false;
                //    GrpJobCard.Visible = false;
                //    GrpBoxDc.Visible = false;
                //    GBPoDetails.Visible = true;
                //    GBPoDetails.BringToFront();
                //    GBPoDetails.Focus();
                //    DataSet DSPO = new DataSet();

                //    txtJobCardNo1.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                //    txtRetItemName1.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                //    txtRetItemCode1.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                //    txtRecQty1.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["AdvisedQty"].Value);
                //    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);


                //    if (ChkInnerDataPO(DtDataPO, ProcessType, "DtDataPO", txtRetItemCode1.Text, txtJobCardNo1.Text) == true)
                //    {
                //        FillInnerGridPO(DtDataPO, "DtDataPO");
                //    }
                //    else
                //    {

                //        if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                //        {
                //            //DSPO = BL.SelectSCGrn(txtJobCardNo1.Text, "PendingPO","","");
                //            DSPO = BL.SelectSCGrn(TxtSGrnNo.Text, "PendingPO", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSSubContCode.Text,"");
                //        }

                //        if (DSPO.Tables.Count >= 0)
                //        {
                //            GrdPODetails.Rows.Clear();
                //            for (int i = 0; i < DSPO.Tables[0].Rows.Count; i++)
                //            {
                //                GrdPODetails.Rows.Add();
                //                GrdPODetails.Rows[i].Cells[0].Value = DSPO.Tables[0].Rows[i]["PoNo"].ToString();
                //                GrdPODetails.Rows[i].Cells[1].Value = Convert.ToDateTime(SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PONo", DSPO.Tables[0].Rows[i]["Pono"].ToString())).ToString("dd/MM/yyyy");
                //                GrdPODetails.Rows[i].Cells[2].Value = DSPO.Tables[0].Rows[i]["PendingQty"].ToString();
                //            }

                //        }

                //    }


                //}
                else if (GrdSCGrn.CurrentCell.ColumnIndex == 27)
                {

                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != "")
                    {
                        MainVisibleStatus("Disable");
                        TxtTrayJobcardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                        //TxPartNo.Text = Convert.ToString(GrdPODetails.Rows[GrdPODetails.CurrentRow.Index].Cells["ItemCode"].Value);
                        TxtReturnItem.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);

                        int row = GrdSCGrn.CurrentRow.Index + 1;
                        TrayDetails.Left = (this.Width / 2) - (TrayDetails.Width / 2);
                        TrayDetails.Top = (this.Height / 3) - (TrayDetails.Height / 3);
                        if (DtData7.Rows.Count >= 1)
                        {
                            int j = 0;
                            j = DtData7.Rows.Count;
                            if ((j > 0))
                            {
                                while ((j > 0))
                                {
                                    if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtTrayJobcardNo.Text &&
                                        DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == TxtReturnItem.Text &&
                                        DtData7.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                    {

                                        FillInnerGridTray(DtData7, "DtData7");
                                        j -= DtData7.Rows.Count;
                                    }
                                    j -= 1;
                                }
                            }

                        }
                        MainVisibleStatus("Disable");
                        TrayDetails.Visible = true;
                        TrayDetails.BringToFront();
                    }



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGridTray(DataTable DataTab7, String st)
        {
            try
            {
                Boolean innerfill = true;
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab7.ToString();
                    if (st == "DtData7")
                    {
                        GrdTray1.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab7.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        if (intj > 0)
                        {
                            for (inti = 0; inti <= intj - 1; inti++)
                            {
                                if ((DtData7.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) &&
                                    (DtData7.Rows[inti]["ReturnItemCode"].ToString() == TxtReturnItem.Text) &&
                                    (DtData7.Rows[inti]["JobCardNo"].ToString() == TxtTrayJobcardNo.Text))
                                {
                                    GrdTray1.Rows.Add();
                                    GrdTray1.Rows[intr].Cells[0].Value = DtData7.Rows[inti]["TrayCode"].ToString();
                                    GrdTray1.Rows[intr].Cells[1].Value = DtData7.Rows[inti]["TrayName"].ToString();
                                    GrdTray1.Rows[intr].Cells[2].Value = DtData7.Rows[inti]["Qty"].ToString();
                                    intr += 1;
                                    innerfill = false;

                                }
                            }
                        }
                        if (innerfill == true)
                        {
                            //DataSet DS = new DataSet();
                            //DS = BL.SelectSCDcDS("", "OperationFill", TxtSubConCode.Text, TxtOpPartNo.Text, "", "", TxtSCPoNo.Text, "", Dtcheck);
                            //if (DS.Tables[0].Rows.Count > 0)
                            //{
                            //    for (inti = 0; inti < DS.Tables[0].Rows.Count; inti++)
                            //    {
                            //        GrdOperation.Rows.Add();
                            //        GrdOperation.Rows[intr].Cells[0].Value = DS.Tables[0].Rows[inti]["OperationCode"].ToString();
                            //        GrdOperation.Rows[intr].Cells[1].Value = DS.Tables[0].Rows[inti]["OperationName"].ToString();
                            //        GrdOperation.Rows[intr].Cells[2].Value = DS.Tables[0].Rows[inti]["Rate"].ToString();
                            //        intr += 1;
                            //    }

                            //}
                        }
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDcRetItemCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDcQty_KeyDown(object sender, KeyEventArgs e)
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

        private void GrdDc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string DCNo, JobCardNo, RetItmeCode, RecQty1;
            Double RecQty = 0, DcQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value) > 0)
                    {
                        DcQty = 0;
                        DCNo = Convert.ToString(GrdSCGrn.Rows[i].Cells["DesMemoNo"].Value);
                        JobCardNo = Convert.ToString(GrdSCGrn.Rows[i].Cells["JobcardNo"].Value);
                        RetItmeCode = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                        RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                        RecQty1 = Convert.ToString(Math.Round(Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value), 0));
                        String rowno1 = Convert.ToString(GrdSCGrn.Rows[i].Index);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + "" + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetItmeCode) & (DtData1.Rows[inti]["RowNo"].ToString() == rowno1))
                            {
                                DcQty = Convert.ToDouble(DataTab.Rows[inti]["Recqty"].ToString());
                                intr += 1;
                            }
                        }
                        if (DcQty == 0)
                        {
                            MessageBox.Show("DC Quantity Mismatch in Row No::" + (i), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        DcQty = 0;
                    }
                    //if (Convert.ToString(GrdSCGrn.Rows[i].Cells["GRNNO"].Value) == "")
                    //{
                    //    MessageBox.Show("DC Quantity Mismatch in Row No::" + (i), SW.strCompanyName);
                    //    StrFlag = false;
                    //    goto End;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("SubContractor DC Date", Convert.ToDateTime(TxtSCGrnDate.Text), Convert.ToDateTime(TxtSCDcDate.Text), "SubContractor GRN Date") == false)
                    {
                        TxtSCDcDate.Text = "";
                        TxtSCDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChk("Bill Date", Convert.ToDateTime(TxtSCGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "SubContractor GRN Date") == false)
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

        private void FrmSCGrn_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Subcontractor GRN");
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

        private void FrmSCGrn_Activated(object sender, EventArgs e)
        {
            try
            {
                //String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp == "")
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //else
                //{
                //    MdlAuto.StrUpate = "1";
                //}
                //String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                //if (Temp1 == "")
                //{
                //    MdlAuto.StrDelete = "0";
                //}
                //else
                //{
                //    MdlAuto.StrDelete = "1";
                //}
                TxtLocationCode.Focus();
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrnType.Text == "General")
                {
                    GrdIssueItem.Tag = "OOOOOOOOO";
                }
                else
                {
                    GrdIssueItem.Tag = "OOOOOOOOO";
                    //GrdIssueItem.Tag = "SSONOOONS";
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SCGrnHd", "SCGrnNo", TxtLocationCode.Text + TxtSCGrnNo.Text + '/' + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        //if (SW.ChkReverseData("GRN No", "Tbl_SCInspHD", "GRNNo", TxtLocationCode.Text + "" + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, "", "", "Receiving Inspection (SubContractor)") == false)
                        //{
                        //    return;
                        //}
                    }
                    //MessageBox.Show("GRNNo  not be Updated", SW.strCompanyName);                    
                    //return;
                    
                }
                if (CmbGrnType.Text == "General")
                {
                    if (ChkInnerGridQty(DtData1) == false)
                    {
                        return;
                    }
                }

                if (SW.ValidateForm(this))
                {
                    //if (TxtShearingDcNo.Text == "" && CmbGrnType.Text == "Shearing")
                    //{
                    //    MessageBox.Show("Shearing Dc No should not be empty", SW.strCompanyName);
                    //    TxtShearingDcNo.Focus();
                    //    return;
                    //}

                    //if (SW.SWGridValidate(GrdSCGrn))
                    //{
                        if (SW.SWGridValidate(GrdIssueItem))
                        {
                            if (CmbGrnType.Text == "General" || CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool" || CmbGrnType.Text == "Discrete")
                            {
                                if (ChkInnerStockQty() == false)
                                {
                                    return;
                                }
                            }
                            else
                            {
                                if (InnerChecking() == false)
                                {
                                    return;
                                }
                               
                                if (ChkInnerStockQtyNew() == false)
                                {
                                    return;
                                }
                            }

                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DCRef()
            {
            try
            {
                if (CmbGrnType.Text == "General" || CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool" )
                {
                   
                    GrpBox1.Visible = false;
                    GrpBox2.Visible = false;
                    GrpBox3.Visible = false;
                    GrpJobCard.Visible = false;
                    GrbShearing.Visible = false;
                    GBPoDetails.Visible = false;
                    GrpBoxDc.Visible = true;
                    GrpBoxDc.BringToFront();
                    GrpBoxDc.Focus();

                    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["ReceiveQty"].Value);
                    string partCode = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", txtReturnItemCode.Text);
                    string rowno2 = Convert.ToString(GrdSCGrn.CurrentCell.RowIndex);
                    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    double dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                    double Norms = 0.0000, NCPB = 1;

                    if (ChkInnerData(DtData1, ProcessType, "DtData1", txtReturnItemCode.Text, txtJobCardNo.Text,rowno2) == true) //&&   (BtnSubmit.Text != "&Submit"))
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    else
                    {
                        SqlConnection con;
                        con = SW.SwotConnection();

                        DataTable DS1 = new DataTable();
                        DataTable DS = new DataTable();
                        GrdDc.Rows.Clear();

                        if (ProcessType == "WithOut Process")
                        {
                            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOMWithOut Process", DtData1, "");
                        }
                        else if (ProcessType == "Rework Item")
                        {
                            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "Rework Item1", DtData1, "");
                        }
                        else if (ProcessType == "Scrap")
                        {
                            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOMScrap Process", DtData1, "");
                        }
                        else
                        {
                            DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "BOM", DtData1, "");

                        }
                        int row1 = DS1.Rows.Count;
                        //  DS = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(),ProcessType, DtData1);
                        int z = 0;
                        int x = 0;

                      //  dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                            for (int j = 0; j < row1; j++)
                            {
                                dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                                if (dPndQty > 0)
                                {
                                    DS = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), DS1.Rows[j]["MaterialCode"].ToString(), ProcessType, DtData1, txtGateInwardNo.Text);
                                    //DataSet Mds = new DataSet();
                                    //Mds = BL.LoadDCGridData(txtGateInwardNo.Text);

                                    int row = DS.Rows.Count;
                                    if (row > 0)
                                    {
                                        // double dReqQty=

                                        for (int i = 0; i < row; i++)
                                        {
                                            //String pndqty = Convert.ToString(dPndQty);
                                            String pendingqty = dPndQty.ToString("0.00");
                                            Double fillqty = Convert.ToDouble(DS.Rows[i]["Qty"].ToString());
                                            String fillqty1 = fillqty.ToString("0.00");
                                            //dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                                           // if (pendingqty == fillqty1)
                                           //// if (dPndQty > 0)
                                           // {


                                               int duprec = 0;
                                            if (GrdDc.Rows.Count > 0)
                                            {
                                                string DCNo = DS.Rows[i]["DcNo"].ToString();
                                                string DCItemCode = DS.Rows[i]["ItemCode"].ToString();
                                                double DCQty = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DCNo, "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DCItemCode));
                                                if (DCQty == 0)
                                                {
                                     DCQty = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DCNo, "JobCardNo", "", "IssueItemCode", DCItemCode));
                                                }

                                                for(int jj=0;jj < GrdDc.Rows.Count;jj++)
                                                {
                                                    if (Convert.ToString(GrdDc.Rows[jj].Cells[0].Value) == DCNo && Convert.ToString(GrdDc.Rows[jj].Cells[2].Value) == DCItemCode && Convert.ToDouble(GrdDc.Rows[jj].Cells[4].Value) == DCQty)
                                                    {
                                                        duprec = 1;
                                                        break;
                                                    }
                                                }
                                                

                                            }


                                            if (duprec == 0)
                                            {

                                                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[1].Value) == Convert.ToString(DS.Rows[i]["DcNo"].ToString()))
                                                {
                                                    GrdDc.Rows.Add();

                                                    GrdDc.Rows[x + z].Cells[0].Value = DS.Rows[i]["DcNo"].ToString();
                                                    GrdDc.Rows[x + z].Cells[1].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString())).ToString("dd/MM/yyyy");
                                                    GrdDc.Rows[x + z].Cells[2].Value = DS.Rows[i]["ItemCode"].ToString();
                                                    GrdDc.Rows[x + z].Cells[3].Value = DS.Rows[i]["IssueItemName"].ToString();
                                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "Scrap")
                                                    {
                                                        GrdDc.Rows[x + z].Cells[4].Value = Convert.ToDouble(SW.SWGetTblFld("Qty", "Tbl_ScScrapStock", "DcNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "ItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                    }
                                                    else
                                                    {
                                                        GrdDc.Rows[x + z].Cells[4].Value = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        if (Convert.ToDouble(GrdDc.Rows[x + z].Cells[4].Value) == 0)
                                                        {
                                                            GrdDc.Rows[x + z].Cells[4].Value = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", "", "IssueItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        }
                                                    }
                                                    Norms = 0;
                                                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                                                    {
                                                        Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", DS.Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        if (Norms == 0)
                                                        {
                                                            Norms = Convert.ToDouble(DS1.Rows[j]["Quantity"].ToString());
                                                        }

                                                    }
                                                    else
                                                    {
                                                        Norms = 1;
                                                    }

                                                    NCPB = Convert.ToDouble(DS1.Rows[j]["NCPB"].ToString());
                                                    //NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", partCode, "MaterialCode", DS.Rows[i]["ItemCode"].ToString(), "revno", DS1.Rows[j]["revno"].ToString());
                                                    if (NCPB == 0)
                                                    {
                                                        NCPB = 1;
                                                    }

                                                    GrdDc.Rows[x + z].Cells[5].Value = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                                                    // if (dPndQty <= ((Math.Round(Convert.ToDouble(DS.Rows[i]["Qty"]) / Norms)* NCPB)))
                                                    if (Math.Round((dPndQty * Norms) / NCPB, 4) <= Math.Round(Convert.ToDouble(DS.Rows[i]["Qty"]), 4))
                                                    {
                                                        GrdDc.Rows[x + z].Cells[6].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                                                        GrdDc.Rows[x + z].Cells[7].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                                                        dPndQty = 0;
                                                    }
                                                    else
                                                    {
                                                        GrdDc.Rows[x + z].Cells[6].Value = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                                                        GrdDc.Rows[x + z].Cells[7].Value = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                                                        dPndQty = dPndQty - (Math.Round(((Convert.ToDouble(DS.Rows[i]["Qty"])) / Norms) * NCPB, 4));
                                                        //  z = dPndQty > 0 ? z + 1 : z = z;

                                                    }
                                                    Double ScrapWeight = 0;
                                                    String a = SW.SWGet_Name("Scrap", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString());
                                                    if (a != "")
                                                    {
                                                        ScrapWeight = Convert.ToDouble(a);
                                                    }
                                                    else
                                                    {
                                                        ScrapWeight = 0;
                                                    }
                                                    // GrdDc.Rows[i].Cells[6].Value = (Math.Round(Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"]))).ToStr;ing();

                                                    GrdDc.Rows[x + z].Cells[9].Value = Convert.ToDouble(GrdDc.Rows[x + z].Cells[7].Value) * ScrapWeight;
                                                    x = x + 1;
                                                }
                                            }
                                        }


                                        for (int i = 0; i < GrdJobCard.RowCount; i++)
                                        {
                                            String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                                            DRow3 = DtData2.NewRow();
                                            DRow3["SCGrnNo"] = Convert.ToString(com);
                                            DRow3["JobCardNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[1].Value);
                                            DRow3["JobCardDate"] = "";
                                            DRow3["SINo"] = Convert.ToInt16(i);
                                            DRow3["RowNo"] = Convert.ToInt16(i);
                                            //DRow3["IssueItemCode"] = Convert.ToString(GrdDc.CurrentRow.Cells[2].Value);
                                            DRow3["IssueItemCode"] = "";
                                            DRow3["ReturnItemCode"] = Convert.ToString(txtReturnItemCode.Text);
                                            DRow3["DcNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[0].Value);
                                            DRow3["JobCardQty"] = Convert.ToDouble(GrdJobCard.Rows[i].Cells[3].Value);


                                            DtData2.Rows.Add(DRow3);
                                            DtAllocate3 = DtData2;
                                        }


                                        InnerDataDelJobCard1(DtData2);
                                    }
                                }


                            
                        }
                    }
                }
                else if (CmbGrnType.Text == "Discrete")
                {
                    GrpBox1.Visible = false;
                    GrpBox2.Visible = false;
                    GrpBox3.Visible = false;
                    GrpJobCard.Visible = false;
                    GrbShearing.Visible = false;
                    GBPoDetails.Visible = false;
                    GrpBoxDc.Visible = true;
                    GrpBoxDc.BringToFront();
                    GrpBoxDc.Focus();

                    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["ReceiveQty"].Value);
                    string partCode = txtReturnItemName.Text;

                    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    double dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                    double Norms = 0.0000, NCPB = 1;

                    if (ChkInnerData(DtData1, ProcessType, "DtData1", txtReturnItemCode.Text, txtJobCardNo.Text, Convert.ToString(GrdSCGrn.CurrentRow.Index)) == true) //&&   (BtnSubmit.Text != "&Submit"))
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    else
                    {
                        SqlConnection con;
                        con = SW.SwotConnection();

                        DataTable DS1 = new DataTable();
                        DataTable DS = new DataTable();
                        GrdDc.Rows.Clear();
                        string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                         // string Sch = SW.SWGet_Name("ScheduleInvoive", "Tbl_salessettingscreen", "1", "1");
                          if (Sch == "1")
                          {
                              DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "Discrete", DtData1, "");

                          }
                          else
                          {
                              DS1 = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(), "DiscreteNew", DtData1, "");
                              
                          }
                        int row1 = DS1.Rows.Count;
                        //  DS = BL.SCGrnDC(TxtLocationCode.Text, TxtSCCode.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value).ToString(), Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value).ToString(),ProcessType, DtData1);
                        int z = 0;
                        int x = 0;
                        
                        if (dPndQty > 0)
                        {
                        for (int j = 0; j < row1; j++)
                        {
                            dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                                
                                if (row1 > 0)
                                {
                                    // double dReqQty=
                                      
                                            GrdDc.Rows.Add();

                                            GrdDc.Rows[x + z].Cells[0].Value = DS1.Rows[j]["DcNo"].ToString();
                                            GrdDc.Rows[x + z].Cells[1].Value = Convert.ToDateTime(SW.SWGet_Name("DesMemoDate", "ViwScDcDetails", "DesMemoNo", DS1.Rows[j]["DcNo"].ToString())).ToString("dd/MM/yyyy");
                                            GrdDc.Rows[x + z].Cells[2].Value = DS1.Rows[j]["ItemCode"].ToString();
                                            GrdDc.Rows[x + z].Cells[3].Value = DS1.Rows[j]["IssueItemName"].ToString();
                                            GrdDc.Rows[x + z].Cells[4].Value = Convert.ToDouble(SW.SWGetTblFld("IssueQuantity", "ViwScDcDetails", "DesMemoNo", DS1.Rows[j]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS1.Rows[j]["ItemCode"].ToString()));
                                            Norms = 0;
                                            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" )
                                            {
                                                Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", DS1.Rows[j]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS1.Rows[j]["ItemCode"].ToString()));
                                            }
                                           

                                            NCPB = Convert.ToDouble(DS1.Rows[j]["NCPB"].ToString());
                                            //NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "ViewBomAlternateItemRMSUBDC", "PartCode", partCode, "MaterialCode", DS.Rows[i]["ItemCode"].ToString(), "revno", DS1.Rows[j]["revno"].ToString());
                                            if (NCPB == 0)
                                            {
                                                NCPB = 1;
                                            }

                                            GrdDc.Rows[x + z].Cells[5].Value = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", DS1.Rows[j]["ItemCode"].ToString());
                                            // if (dPndQty <= ((Math.Round(Convert.ToDouble(DS.Rows[i]["Qty"]) / Norms)* NCPB)))
                                            if (Math.Round((dPndQty * Norms) / NCPB, 4) <= Math.Round(Convert.ToDouble(DS1.Rows[j]["Qty"]), 4))
                                            {
                                                GrdDc.Rows[x + z].Cells[6].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                                                GrdDc.Rows[x + z].Cells[7].Value = Math.Round((dPndQty * Norms) / NCPB, 4);
                                                dPndQty = 0;
                                            }
                                            else
                                            {
                                                GrdDc.Rows[x + z].Cells[6].Value = Convert.ToDouble(DS1.Rows[j]["Qty"]).ToString();
                                                GrdDc.Rows[x + z].Cells[7].Value = Convert.ToDouble(DS1.Rows[j]["Qty"]).ToString();
                                                dPndQty = dPndQty - (Math.Round(((Convert.ToDouble(DS1.Rows[j]["Qty"])) / Norms) * NCPB, 4));
                                                //  z = dPndQty > 0 ? z + 1 : z = z;

                                            }
                                            // GrdDc.Rows[i].Cells[6].Value = (Math.Round(Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"]))).ToString();  
                                            x = x + 1;
                                    for (int i = 0; i < GrdJobCard.RowCount; i++)
                                    {
                                        String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                                        DRow3 = DtData2.NewRow();
                                        DRow3["SCGrnNo"] = Convert.ToString(com);
                                        DRow3["JobCardNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[1].Value);
                                        DRow3["JobCardDate"] = "";
                                        DRow3["SINo"] = Convert.ToInt16(i);
                                        DRow3["RowNo"] = Convert.ToInt16(i);
                                        //DRow3["IssueItemCode"] = Convert.ToString(GrdDc.CurrentRow.Cells[2].Value);
                                        DRow3["IssueItemCode"] = "";
                                        DRow3["ReturnItemCode"] = Convert.ToString(txtReturnItemCode.Text);
                                        DRow3["DcNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[0].Value);
                                        DRow3["JobCardQty"] = Convert.ToDouble(GrdJobCard.Rows[i].Cells[3].Value);


                                        DtData2.Rows.Add(DRow3);
                                        DtAllocate3 = DtData2;
                                    }
                                    InnerDataDelJobCard1(DtData2);
                                }
                            }



                        }
                    }
                }
                else if (CmbGrnType.Text == "Tool")
                {
                    GrpBox1.Visible = false;
                    GrpBox2.Visible = false;
                    GrpBox3.Visible = false;
                    GrpJobCard.Visible = false;
                    GrbShearing.Visible = false;
                    GBPoDetails.Visible = false;
                    GrpBoxDc.Visible = true;
                    GrpBoxDc.BringToFront();
                    GrpBoxDc.Focus();
                    //GrdDc.

                    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["ReceiveQty"].Value);
                    //string partCode = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", txtReturnItemCode.Text);

                    string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);

                    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    double dPndQty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                    FillInnerGrid(DtData1, "DtData1");
                    //double Norms = 0.0000, NCPB = 1;


                }
                else
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    {

                        GrpBox1.Visible = false;
                        GrpBox2.Visible = false;
                        GrpBox3.Visible = false;
                        GrbShearing.Visible = true;
                        GrpJobCard.Visible = false;
                        GBPoDetails.Visible = false;
                        GrpBoxDc.Visible = false;
                        GrbShearing.BringToFront();
                        GrbShearing.Focus();

                        //txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
                        TxtShearingItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemName"].Value);
                        TxtShearingItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);
                        TxtshearWeight.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["Weight"].Value);
                        txtLength.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["Length"].Value));
                        TxtWidth.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["Width1"].Value));
                        TxtThickness.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ThickNess"].Value));
                        TxtLayoutNo.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value));
                        txtSheDCNO.Text = (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value));
                        TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                        txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                        txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                        txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                        //string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[0].Value);

                        String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                        String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells["PndQty"].Value);
                        //double Norms = 0.0000;

                        GrdIssueItem.Rows.Clear();
                        TxtComPonent.Clear();
                        TxtScrapCode.Clear();
                        TxtScrapItemName.Clear();
                        TxtScrapWeight.Clear();
                        TxtDeviation.Clear();
                        TxtTotalWeightShearing.Text = "0.00";
                        TxtCutBit.Clear();
                        Txtscrap.Clear();
                        Txtscrapper.Clear();
                        InnerDataCheck(DtData6, "DtData6");
                        if (DtData6.Rows.Count >= 1 && Flag == false)
                        {
                            FillInnerGrid5(DtData6, "DtData6");
                            Flag = true;
                            WeightTotal();
                        }
                        InnerDataCheck(DtData5, "DtData1");
                        if (DtData5.Rows.Count >= 1 && Flag == false)
                        {
                            FillInnerGrid5(DtData5, "DtData5");
                            Flag = true;
                            WeightTotal();
                            return;
                        }
                        else
                        {
                            if ((BtnSubmit.Text == "&Submit") && (SW.strCompanyName == "CKB"))
                            { 
                            
                            }
                        }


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
        private void SubTotal1()
        {
            try
            {
                Double _TotalAmt = 0;
                double dblTotal = 0, CrTotal = 0;

                Double _Amount, _GridAmount, GST, CGST, SGST;
                _Amount = 0; _TotalAmt = 0; GST = 0; CGST = 0; SGST = 0; 
                //if (GridBOM.RowCount >= 2)
                //{

                for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                {
                   
                        _GridAmount = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[10].Value);
                       // _Amount = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[15].Value);

                    //    GrdSCGrn.Rows[i].Cells[13].Value = (fweight * _GridAmount);
                        //GST = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[16].Value);
                        //GrdSCGrn.Rows[i].Cells[17].Value = GST1 - GST;
                    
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
        

        private void TxtSGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SCGrn");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSGrnNo, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SCGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCGrn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                
                ////GrdOperation.Rows.Clear();
                //if (TxtSGrnNo.Text != "")
                //{
                //    DataSet DS = new DataSet();
                //   DS = BL.SelectSCGrn(TxtSGrnNo.Text, "Textchanged", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSSubContCode.Text);
                //    GrdOperation.DataSource = DS.Tables[0];
                //    //int row = DS.Tables[0].Rows.Count;
                //    //if (row>0)
                //    //{
                //    //    for(int i=0;i<row;i++)
                //    //    {
                //    //        GrdOperation.Rows.Add();
                //    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SCGrnNo"].ToString();
                //    //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["SCGrnDate"]).ToString("dd/MM/yyyy");
                //    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubContCode"].ToString();
                //    //        GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubContName"].ToString();
                //    //    }
                //    //}
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayTrayTable(String SCGrnNo, String Type)
        {
            try
            {
                try
                {

                    GrdTray1.Rows.Clear();
                    DtData7 = BL.InneSCGrn(SCGrnNo, "SelectTray", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "");
                    int row = DtData7.Rows.Count;

                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdTray1.Rows.Add();
                            GrdTray1.Rows[i].Cells["TrayCode"].Value = DtData7.Rows[i]["TrayCode"].ToString();
                            GrdTray1.Rows[i].Cells["TrayName"].Value = DtData7.Rows[i]["TrayName"].ToString();
                            GrdTray1.Rows[i].Cells["Quantity"].Value = DtData7.Rows[i]["Qty"].ToString();
                        }

                    }
                
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value) != null)
                {

                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Subcontractor GRN");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                     
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value));
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        //if (sps[0].Length == 13)
                        //{
                            TxtSCGrnNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        //}
                        //else
                        //{
                        //    TxtSCGrnNo.Text = sps[0].Substring(sps[0].Length - 7, 7);
                        //}
              
                        TxtAccYear.Text = sps[1];

                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value));
                        DisplayDCTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "SelectDC");
                        DisplayPOTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "SelectPODetails");
                        DisplayInnerTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value));
                        DisplayMGRNNOTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "SelectPODetails");
                        DisplayTrayTable(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "SelectTray");
                        TbSCGRN.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                        TbSCGRN.Focus();

                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Subcontractor GRN");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("GRN No", "Tbl_SCInspHD", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "", "", "Receiving Inspection (SubContractor)"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.InneSCGrn(Convert.ToString(GrdOperation.CurrentRow.Cells["SCGrnNo"].Value), "Delete","","",MdlAuto.StrAccYear,TxtFrom.Text,TxtTo.Text,"","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                TxtSItemCode.Clear();
                                TxtSGrnNo.Clear();
                                TxtSSubContCode.Clear();
                                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                                {
                                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                                }
                                FillGrid1();
                                TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                            }

                        }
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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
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
                    SW.SetFunctionalrights("Stores", "Subcontractor GRN");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    DtDataPO.Rows.Clear();
                    GrdDc.Rows.Clear();
                    GrdSCGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    CmbGrnType.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtLocationCode.Focus();
                    GrdTray1.Rows.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbGrnType.Text != "")
                    {
                        if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "")
                        {
                            MessageBox.Show("Seelct Process Type");
                            return;
                        }
                    }
                    if (GrdSCGrn.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                        FrmVNew.Show(this);
                    }
                    if (CmbGrnType.Text == "Shearing")
                    {
                        //if (TxtShearingDcNo.Text != "")
                        //{
                            if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                                FrmV.Show(this);
                            }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please Select Shearing Dc No");
                        //}
                    }

                    if (CmbGrnType.Text == "Warehouse" && Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "WithOut Process")
                    {
                        if (TxtShearingDcNo.Text != "")
                        {
                            if (GrdSCGrn.CurrentCell.ColumnIndex == 4)
                            {
                                Callsearch("warehouseItem");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Select Shearing Dc No");
                        }
                    }

                     
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSItemCode.Clear();
                TxtSGrnNo.Clear();
                TxtSSubContCode.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSGrnNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSCGRN_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSCGRN.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    GrdDc.Rows.Clear();
                    GrdSCGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    CmbGrnType.Text = "General";
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdDc.Rows.Clear();
                        GrdSCGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CmbGrnType.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        TxtGrnTime.Text = DateTime.Now.ToString("hh:mm tt");
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                TxtSCCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCGrnNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdDc_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
            if (GrdDc.CurrentCell.ColumnIndex == 10)
            {

                string DcNo = Convert.ToString(GrdDc.CurrentRow.Cells[0].Value);
                string Issuecode = Convert.ToString(GrdDc.CurrentRow.Cells[2].Value);
                double DcQty = 0.0;
                if (!string.IsNullOrEmpty(Convert.ToString(GrdDc.CurrentRow.Cells[7].Value)))
                {
                    DcQty = Convert.ToDouble(GrdDc.CurrentRow.Cells[7].Value);
                }

                txtJobDcQty.Text = Convert.ToString(GrdDc.CurrentRow.Cells[7].Value);




                GrpBox1.Visible = false;
                GrpBox2.Visible = false;
                GrpBox3.Visible = false;
                GrpBoxDc.Visible = false;
                GrpJobCard.Visible = true;
                GrpJobCard.BringToFront();
                GrpJobCard.Focus();

                double NeedQty = 0, StkQty = 0, BalQty = 0, ActQty = 0;

                if (DtData1.Rows.Count >= 1)
                {
                    FillJobCardGrid(DtData1, "DtData1", txtReturnItemCode.Text, DcNo, Issuecode);
                }
                else
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    GrdJobCard.Rows.Clear();
                    DataSet DS = new DataSet();
                    String StrSql = "select *  from Tbl_SCStock  where LocationCode='" + TxtLocationCode.Text + "' and ScCode='" + TxtSCCode.Text + "' and DcNo='" + DcNo.ToString() + "'  and ItemCode='" + Issuecode + "' and Qty >0 Order By JobCardNo";
                    SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                    SDA.Fill(DS, "Tbl_SCDcHd");

                    NeedQty = DcQty;

                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"]);

                            if (NeedQty > @StkQty)
                            {
                                BalQty = NeedQty - StkQty;
                                ActQty = StkQty;
                            }
                            else
                            {
                                BalQty = 0;
                                ActQty = NeedQty;

                            }

                            if (NeedQty > 0)
                            {
                                GrdJobCard.Rows.Add();
                                GrdJobCard.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DcNo"].ToString();
                                GrdJobCard.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                                GrdJobCard.Rows[i].Cells[2].Value = "";
                                GrdJobCard.Rows[i].Cells[3].Value = ActQty.ToString();
                                NeedQty = BalQty;
                            }


                        }
                    }
                    con.Close();
                    SDA.Dispose();


                }

                GrpJobCard.Visible = true;
                GrpJobCard.BringToFront();

            }
        }

        private void BtnJobOk_Click(object sender, EventArgs e)
        {
            try
            {




                if (Convert.ToString(GrdDc.CurrentRow.Cells[0].Value) != String.Empty)
                {


                    Double a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(txtJobDcQty.Text);


                    for (int i = 0; i < GrdJobCard.Rows.Count - 1; i++)
                    {
                        a = a + Convert.ToDouble(GrdJobCard.Rows[i].Cells[3].Value);
                    }

                    if (Convert.ToDouble(VntQty) != a)
                    {
                        MessageBox.Show("Check the JobCard Quantity:" + VntQty, SW.strCompanyName);
                        return;
                    }



                    InnerDataDelJobCard(DtData2);


                    for (int i = 0; i < GrdJobCard.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                        DRow3 = DtData2.NewRow();
                        DRow3["SCGrnNo"] = Convert.ToString(com);
                        DRow3["JobCardNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[1].Value);
                        DRow3["JobCardDate"] = "";
                        DRow3["SINo"] = Convert.ToInt16(i);
                        DRow3["RowNo"] = Convert.ToInt16(i);
                        DRow3["IssueItemCode"] = Convert.ToString(GrdDc.CurrentRow.Cells[2].Value);
                        DRow3["ReturnItemCode"] = Convert.ToString(txtReturnItemCode.Text);
                        DRow3["DcNo"] = Convert.ToString(GrdJobCard.Rows[i].Cells[0].Value);
                        DRow3["JobCardQty"] = Convert.ToDouble(GrdJobCard.Rows[i].Cells[3].Value);


                        DtData2.Rows.Add(DRow3);
                        DtAllocate3 = DtData2;
                    }

                    GrpJobCard.Visible = false;
                    GrpBox1.Visible = false;
                    GrpBox2.Visible = false;
                    GrpBox3.Visible = false;
                    GrpBoxDc.Visible = true;
                    GrpBoxDc.BringToFront();


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnJobCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GrpBoxDc.Visible = true;
                GrdJobCard.Rows.Clear();
                GrpBox1.Visible = false;
                GrpBox2.Visible = false;
                GrpBox3.Visible = false;
                GrpBoxDc.BringToFront();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_TextChanged(object sender, EventArgs e)
        {
            TxtSCDcNo.Focus();
        }

        private void TxtSCDcNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSCDcDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {

        }

        private void txtGateInwardDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtGateInwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInward");
                        //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        //FrmV.Show(this);
                        SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                        FrmVNew.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGateInwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInward");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    //FrmV.Show(this);
                    SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                    FrmVNew.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGateInwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("GateInward");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    //FrmV.Show(this);
                    SWOT_MFG.FrmViewNew FrmVNew = new SWOT_MFG.FrmViewNew(this, "SCGrn");
                    FrmVNew.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }



        private bool ChkInnerData(DataTable DataTab, String ProcessType, String st, string RetCode, string JobCardNo, string rowno2)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
            {
                 
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdDc.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["WithOutProcess"].ToString() == ProcessType) & (Convert.ToInt16(DtData1.Rows[inti]["RowNo"].ToString()) == Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex))))
                        //if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["WithOutProcess"].ToString() == ProcessType)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

        private bool ChkInnerDataNew(DataTable DataTab, String st, string RetCode)
        {
            bool ChkInnerData = false;
            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdDc.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetCode)))
                        {
                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }
            return ChkInnerData;
        }

        private void GrpBoxDc_Enter(object sender, EventArgs e)
        {

        }



        private bool ChkAssQty()
        {

            bool ChkAssQty = true;
            DataSet DS = new DataSet();
            DS = BL.ChkScGrnAssQty(TxtLocationCode.Text + "" + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value), txtJobCardNo.Text, txtReturnItemCode.Text, Convert.ToDouble(TxtReceivedQty.Text), DtData1, DtData2, "InnerStock");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
                {
                    ChkAssQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkAssQty = false;
                }
            }

            return ChkAssQty;
        }


        private void GrdSCGrn_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && string.IsNullOrEmpty(Convert.ToString(GrdSCGrn.Rows[0].Cells["ProcessType"].Value)))
            {
                int RowCount = GrdSCGrn.RowCount;
                if (RowCount == 1)
                {
                    RowCount = GrdSCGrn.RowCount;
                    GrdSCGrn.Rows.Add();
                    {

                        GrdSCGrn.Rows[RowCount - 1].Cells["ProcessType"].Value = "With Process";
                    }
                }
            }
        }

        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {

        }
        private void CalculateTotal()
        {

            Double totrevqty;
            Double RecQty;
            totrevqty = 0;

            for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
            {
                if (GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value)))
                    {
                        RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["ReceiveQty"].Value);
                        totrevqty = totrevqty + Convert.ToDouble(RecQty);
                    }
                }
            }

            txtTotal.Text = Math.Round(totrevqty, 2).ToString();
        }

        private void GrdSCGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {           
            if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
            {
                WeightCalNew();
               
                CalculateTotal();
            }

            if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
            {
                for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value) != "")
                    {
                        if (Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value) == "")
                        {

                        }
                    }
                }
            }
            if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
            {
                if (CmbGrnType.Text == "Shearing")
                {
                    WeightCalNew();
                    ShearingStockcheck();
                }
            }
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (GrdSCGrn.CurrentCell.ColumnIndex == 8)
            //    {
            //          String InwardQty="";

            //        for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
            //        {
            //           InwardQty= SW.SWGet_NameTwo("InwardQty", "Tbl_SupGateInward", "InwardNo",txtGateInwardNo.Text, "Itemcode", Convert.ToString(GrdSCGrn.Rows[i].Cells[2].Value));
            //           if (Convert.ToDouble(InwardQty) < Convert.ToDouble(GrdSCGrn.Rows[i].Cells[8].Value))
            //            {
            //                GrdSCGrn.Rows[i].Cells[8].Value = "0.00";
            //                MessageBox.Show("Inward Quanlity is Greater than DC Pending Qty ");

            //            }
            //        }
            //    }
            //}
        }

        private void GrdSCGrn_Leave(object sender, EventArgs e)
        {
            if (GrdSCGrn.CurrentCell.ColumnIndex == 10)
            {
                WeightCalNew();
                CalculateTotal();
            }
        }


        private bool Holidays(DateTime startDate, DateTime endDate)
        {

            bool flag = true;
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            var testDate = startDate;
            switch (testDate.DayOfWeek)
            {

                case DayOfWeek.Sunday:
                    flag = false;
                    break;

                case DayOfWeek.Saturday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count = dt.Rows.Count;
                    if (count != 0)
                    {
                        flag = false;
                        return false;
                    }
                    dt1 = BL.Autolock("CheckNonworkSat", dt2, Convert.ToString(testDate), "");
                    int count2 = dt1.Rows.Count;
                    if (count2 != 0)
                    {
                        flag = false;
                        return false;
                    }

                    break;
                case DayOfWeek.Friday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count1 = dt.Rows.Count;
                    if (count1 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Thursday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count3 = dt.Rows.Count;
                    if (count3 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Wednesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count4 = dt.Rows.Count;
                    if (count4 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Tuesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count5 = dt.Rows.Count;
                    if (count5 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
                case DayOfWeek.Monday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count6 = dt.Rows.Count;
                    if (count6 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
            }
            return flag;


        }



        private bool Check(string GrnNo)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_GateInward", "InwardNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {

                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }

                }




            }
            return Check;

        }



        private bool RepeatedCheck(DateTime GrnDate)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            //DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "SCGrnNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {

                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }

                }




            }
            return Check;

        }


        private void checklock(string Code)
        {
            DataTable Dt = new DataTable();
            DataTable LockDt = new DataTable();
            Dt = BL.Autolock("PendingGateinwardSubCon", LockDt, MdlAuto.StrAccYear, Code);
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    if (Check(Dt.Rows[i]["InwardNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectSubconGrn", LockDt, "", Dt.Rows[i]["InwardNo"].ToString());
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Subcontractor GRN");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_NameTwo("EntryDate", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Subcontractor GRN");
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == false)
                            {
                                dt1 = BL.Autolock("UpdateSubconGrn", LockDt, Dt.Rows[i]["InwardNo"].ToString(), "");
                            }
                            else
                            {

                            }

                        }

                        else
                        {

                            DRow4 = DtData4.NewRow();
                            DRow4["Type"] = "Subcontractor GRN";
                            DRow4["TransactionNo"] = Dt.Rows[i]["InwardNo"].ToString();
                            DRow4["TransactionDate"] = Dt.Rows[i]["InwardDate"];
                            DRow4["CustomerCode"] = Dt.Rows[i]["VendorCode"];
                            DRow4["ItemCode"] = "";
                            DRow4["Flag"] = 0;
                            DRow4["SINO"] = Convert.ToInt32(i + 1);
                            DtData4.Rows.Add(DRow4);
                            DtAllocate4 = DtData4;
                        }
                    }
                }

                Dt = BL.Autolock("SubconGrnInsert", DtAllocate4, Code, "");
                DtData4.Rows.Clear();
                DtAllocate4.Rows.Clear();
            }

        }

        private void GBPoDetails_Enter(object sender, EventArgs e)
        {

        }

        private void BtnPOOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdPODetails))
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
                    {

                        ChkPOPndQty();

                        InnerPODataDel(DtDataPO);
                        Double a = 0.0,  VntQty;
                        VntQty = Convert.ToDouble(txtRecQty1.Text);


                        for (int i = 0; i < GrdPODetails.Rows.Count - 1; i++)
                        {
                            a = a + Convert.ToDouble(GrdPODetails.Rows[i].Cells[3].Value);
                        }

                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Mismatched Received Qty and PO Qty:" + VntQty, SW.strCompanyName);
                            return;
                        }


                        for (int i = 0; i < GrdPODetails.RowCount - 1; i++)
                        {
                            if (Convert.ToDouble(GrdPODetails.Rows[i].Cells[3].Value) > 0)
                            {

                                String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                                DRowPO = DtDataPO.NewRow();
                                DRowPO["SCGrnNo"] = Convert.ToString(com);
                                DRowPO["JobCardNo"] = txtJobCardNo1.Text;
                                DRowPO["RetItemCode"] = txtRetItemCode1.Text;
                                DRowPO["PoNo"] = Convert.ToString(GrdPODetails.Rows[i].Cells[0].Value);
                                DRowPO["PendingQty"] = Convert.ToDouble(GrdPODetails.Rows[i].Cells[2].Value);
                                DRowPO["POQty"] = Convert.ToDouble(GrdPODetails.Rows[i].Cells[3].Value);
                                DRowPO["SlNo"] = Convert.ToInt32(i + 1);
                                DRowPO["RowNo"] = Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex);
                                DRowPO["WithOutProcess"] = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
                                DtDataPO.Rows.Add(DRowPO);
                                DtAllocatePO = DtDataPO;
                            }

                        }


                        MainVisibleStatus("Enable");
                        GrpBox1.Visible = true;
                        GrpBox2.Visible = true;
                        GrpBox3.Visible = true;
                        GrpBoxDc.Visible = false;
                        GBPoDetails.Visible = false;
                        GrdSCGrn.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        DTP3.Visible = true;
                        LblHelp1.Visible = false;
                        LblHelp2.Visible = false;
                        LblDate.Visible = false;



                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void POCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GrpBoxDc.Visible = false;
                GrdDc.Rows.Clear();
                GBPoDetails.Visible = false;
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                GrpBox1.BringToFront();
                GrpBox2.BringToFront();
                GrpBox3.BringToFront();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerPODataDelete(DataTable DT1, String JobCardNo, String RetItemCode, String ProcessType)
        {
            try
            {
                String VntSCGrnNo = Convert.ToString(TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtDataPO.Rows[j - 1]["SCGrnNo"].ToString() == VntSCGrnNo) && (DtDataPO.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) && (DtDataPO.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode) && (DtDataPO.Rows[j - 1]["WithOutProcess"].ToString() == ProcessType))
                        {
                            DtDataPO.Rows.Remove(DtData1.Rows[j - 1]);
                        }

                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void ChkPOPndQty()
        {
            double PndQty = 0.0, POQty = 0.0;
            for (int i = 0; i <= GrdPODetails.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GrdPODetails.Rows[i].Cells[3].Value) > 0)
                {
                    PndQty = Convert.ToDouble(GrdPODetails.Rows[i].Cells[2].Value);
                    POQty = Convert.ToDouble(GrdPODetails.Rows[i].Cells[3].Value);
                    if (POQty > PndQty)
                    {
                        MessageBox.Show("PO Qty Should Not Be Greater Then Pending Qty", SW.strCompanyName);
                        GrdPODetails.Rows[i].Cells[3].Value = "0.0";
                        return;
                    }
                }
            }
        }

        private bool ChkInnerDataPO(DataTable DataTab, String ProcessType, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerDataPO = false;

            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtDataPO")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtDataPO.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtDataPO.Rows[inti]["RetItemCode"].ToString() == RetCode) & (DtDataPO.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtDataPO.Rows[inti]["WithOutProcess"].ToString() == ProcessType)))
                        {

                            ChkInnerDataPO = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerDataPO;

        }

        private void GrdPODetails_Leave(object sender, EventArgs e)
        {
            try
            {

                if (GrdPODetails.CurrentCell.ColumnIndex == 2 || GrdPODetails.CurrentCell.ColumnIndex == 3)
                {
                   
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPODetails_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPODetails.CurrentCell.ColumnIndex == 2 || GrdPODetails.CurrentCell.ColumnIndex == 3)
                {
                    
                    ChkDcPndQty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPODetails_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdPODetails.CurrentCell.ColumnIndex == 2 || GrdPODetails.CurrentCell.ColumnIndex == 3)
                {
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


       
        private bool ChkInnerQty()
        {

            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("WithOutProcess", typeof(string)));
                DTMain.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DTMain.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("POQty", typeof(double)));

                for (int i = 0; i <= GrdSCGrn.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["WithOutProcess"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["ProcessType"].Value);
                        DRow1["JobCardNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["JobcardNo"].Value);
                        DRow1["RetItemCode"] = Convert.ToString(GrdSCGrn.Rows[i].Cells["RetitemCode"].Value);
                        DRow1["POQty"] = Convert.ToDouble(GrdSCGrn.Rows[i].Cells["AdvisedQty"].Value);
                        DTMain.Rows.Add(DRow1);
                    }
                }

                if (DTMain.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["JobCardNo"].ToString() != "" && DTMain.Rows[i]["RetItemCode"].ToString() != "")
                        {
                            var Results = from row in DtDataPO.AsEnumerable()
                                          where ((row.Field<string>("WithOutProcess") == DTMain.Rows[i]["WithOutProcess"].ToString()) && (row.Field<string>("JobCardNo") == DTMain.Rows[i]["JobCardNo"].ToString()) && (row.Field<string>("RetItemCode") == DTMain.Rows[i]["RetItemCode"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DtDataPO.AsEnumerable()
                                              where ((row.Field<string>("WithOutProcess") == DTMain.Rows[i]["WithOutProcess"].ToString()) && (row.Field<string>("RetItemCode") == DTMain.Rows[i]["RetItemCode"].ToString()) && (row.Field<string>("JobCardNo") == DTMain.Rows[i]["JobCardNo"].ToString()))
                                              group row by new { WithOutProcess = row.Field<string>("WithOutProcess"), JobCardno = row.Field<string>("JobCardNo"), RetItemCode = row.Field<string>("RetItemCode") } into grp
                                              select new
                                              {
                                                  WithOutProcess = grp.Key.WithOutProcess,
                                                  RetItemCode = grp.Key.RetItemCode,
                                                  JobCardno = grp.Key.JobCardno,
                                                  POQty = grp.Sum(r => r.Field<double>("POQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("WithOutProcess", typeof(string));
                                dt.Columns.Add("RetItemCode", typeof(string));
                                dt.Columns.Add("JobCardNo", typeof(string));
                                dt.Columns.Add("POQty", typeof(double));

                                foreach (var item in newSort)
                                {
                                    dt.Rows.Add(item.WithOutProcess, item.RetItemCode, item.JobCardno, item.POQty);
                                }

                                if (DTMain.Rows[i]["POQty"].ToString() != dt.Rows[0]["POQty"].ToString())
                                {
                                    int k = i + 1;
                                    MessageBox.Show("PO Qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }

                            }
                            else
                            {
                                int k = i + 1;
                                MessageBox.Show("PO Details should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }
                        }

                    }
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }

        private void GrdPODetails_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {

                    if (GrdPODetails.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("PendingPO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPODetails_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdPODetails_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPODetails.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("PendingPO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void GrdPODetails_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdPODetails.CurrentCell.ColumnIndex == 2 || GrdPODetails.CurrentCell.ColumnIndex == 3)
                {
                 
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }




        private bool ChkInnerStockQty()
        {

            bool ChkInnerStockQty = true;
            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
            if (ProcessType == "")
            {
                DataTable DT = new DataTable();
                DT = BL.SeelctSCGRNInnerStock("InnerChkNewScrap", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, TxtSCCode.Text, "", TxtLocationCode.Text, DtData1, DtData1);

                int row = DT.Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                    {
                        ChkInnerStockQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkInnerStockQty = false;
                    }
                }
            }
            else
            {
                DataTable DT = new DataTable();
                DT = BL.SeelctSCGRNInnerStock("InnerChk", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, TxtSCCode.Text, "", TxtLocationCode.Text, DtData1, DtData1);

                int row = DT.Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                    {
                        ChkInnerStockQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkInnerStockQty = false;
                    }
                }
            }
            return ChkInnerStockQty;
        }

        private bool ChkInnerStockQtyNew()
        {

            bool ChkInnerStockQty = true;
            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value);
            if (ProcessType == "")
            {
                DataTable DT = new DataTable();
                DT = BL.SeelctSCGRNInnerStock("InnerChkNewScrap", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, TxtSCCode.Text, "", TxtLocationCode.Text, DtData1, DtData1);

                int row = DT.Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                    {
                        ChkInnerStockQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkInnerStockQty = false;
                    }
                }
            }
            else
            {
                DataTable DT = new DataTable();

                DT = BL.SeelctSCGRNInnerStock("InnerChkNew", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, TxtSCCode.Text, "", TxtLocationCode.Text, DtData1, DtData1);

                int row = DT.Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                    {
                        ChkInnerStockQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkInnerStockQty = false;
                    }
                }
            }
            return ChkInnerStockQty;
        }

        private void CmbGrnType_SelectedIndexChanged(object sender, EventArgs e)
        {
            txtGateInwardNo.Clear();
            txtGateInwardDate.Clear();
            TxtSCCode.Clear();
            TxtSCName.Clear();  
            TxtSCDcNo.Clear();
            TxtSCDcDate.Clear();
            TxtBillNo.Clear();
            TxtBillDate.Clear();
            GrdSCGrn.Rows.Clear();
            if (CmbGrnType.Text == "Shearing")
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = false;
                GrdSCGrn.Columns["AdvisedQty"].Visible = false;          
                GrdSCGrn.Columns["PurchaseUom"].Visible = true;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = true;
                GrdSCGrn.Columns["Length"].Visible = true;
                GrdSCGrn.Columns["Width1"].Visible = true;
                GrdSCGrn.Columns["ThickNess"].Visible = true;
                GrdSCGrn.Columns["Density"].Visible = true;
                GrdSCGrn.Columns["Weight"].Visible = true;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "Req Item";
                GrdSCGrn.Columns["LayOutNo"].Visible = true;
                GrdSCGrn.Columns["ShearingDcNo"].Visible = true;
                GrdSCGrn.Columns["Shearingdcdate"].Visible = true;


                TxtShearingDcNo.Visible = false;
                TxtShearingDcDate.Visible = false;
                lblShearing.Visible = false;
                lblShearingDate.Visible = false;
                lblShearing.Text = "Shearing DC No :";
                lblShearingDate.Text = "Shearing DC Date :";
                GrdSCGrn.Columns[20].Visible = false;
            }
            else  if (CmbGrnType.Text == "Laser")
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = false;
                GrdSCGrn.Columns["AdvisedQty"].Visible = false;
                GrdSCGrn.Columns["PurchaseUom"].Visible = true;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = true;
                GrdSCGrn.Columns["Length"].Visible = true;
                GrdSCGrn.Columns["Width1"].Visible = true;
                GrdSCGrn.Columns["ThickNess"].Visible = true;
                GrdSCGrn.Columns["Density"].Visible = true;
                GrdSCGrn.Columns["Weight"].Visible = true;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "Req Item";
                GrdSCGrn.Columns["LayOutNo"].Visible = true;
                GrdSCGrn.Columns["ShearingDcNo"].Visible = true;
                GrdSCGrn.Columns["Shearingdcdate"].Visible = true;


                TxtShearingDcNo.Visible = false;
                TxtShearingDcDate.Visible = false;
                lblShearing.Visible = false;
                lblShearingDate.Visible = false;
                lblShearing.Text = "Laser DC No :";
                lblShearingDate.Text = "Laser DC Date :";
                GrdSCGrn.Columns[20].Visible = false;
            }
            else if (CmbGrnType.Text == "Warehouse")
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = false;
                GrdSCGrn.Columns["AdvisedQty"].Visible = false;
                GrdSCGrn.Columns["PurchaseUom"].Visible = true;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = true;
                GrdSCGrn.Columns["Length"].Visible = true;
                GrdSCGrn.Columns["Width1"].Visible = true;
                GrdSCGrn.Columns["ThickNess"].Visible = true;
                GrdSCGrn.Columns["Density"].Visible = true;
                GrdSCGrn.Columns["Weight"].Visible = true;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "Req Item";
                GrdSCGrn.Columns["LayOutNo"].Visible =false;
                lblShearing.Text = "Warehouse DC No :";
                TxtShearingDcNo.Visible = true;
                TxtShearingDcDate.Visible = true;
                lblShearing.Visible = true;
                lblShearingDate.Visible = true;
                lblShearingDate.Text = "Warehouse DC Date :";
                GrdSCGrn.Columns[20].Visible = false;
                
            }
            else if (CmbGrnType.Text == "NPD")
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = true;
                GrdSCGrn.Columns["AdvisedQty"].Visible = true;
                GrdSCGrn.Columns["PurchaseUom"].Visible = false;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = false;
                GrdSCGrn.Columns["Length"].Visible = false;
                GrdSCGrn.Columns["Width1"].Visible = false;
                GrdSCGrn.Columns["ThickNess"].Visible = false;
                GrdSCGrn.Columns["Density"].Visible = false;
                GrdSCGrn.Columns["Weight"].Visible = false;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Return Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Return Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "DC";
                GrdSCGrn.Columns["LayOutNo"].Visible = false;
                TxtShearingDcNo.Visible = false;
                TxtShearingDcDate.Visible = false;
                lblShearing.Visible = false;
                GrdDc.Enabled = true;
                lblShearingDate.Visible = false;
                GrdSCGrn.Columns[13].Visible = false;
                GrdSCGrn.Columns[20].Visible = false;
                GrdSCGrn.Columns[21].Visible = false;
            }
            else if (CmbGrnType.Text == "Tool")
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = true;
                GrdSCGrn.Columns["AdvisedQty"].Visible = true;
                GrdSCGrn.Columns["PurchaseUom"].Visible = false;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = false;
                GrdSCGrn.Columns["Length"].Visible = false;
                GrdSCGrn.Columns["Width1"].Visible = false;
                GrdSCGrn.Columns["ThickNess"].Visible = false;
                GrdSCGrn.Columns["Density"].Visible = false;
                GrdSCGrn.Columns["Weight"].Visible = false;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Return Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Return Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "DC";
                GrdSCGrn.Columns["LayOutNo"].Visible = false;
                TxtShearingDcNo.Visible = false;
                TxtShearingDcDate.Visible = false;
                lblShearing.Visible = false;
                GrdDc.Enabled = true;
                lblShearingDate.Visible = false;
                GrdSCGrn.Columns[13].Visible = false;
                GrdSCGrn.Columns[20].Visible = false;
                GrdSCGrn.Columns[21].Visible = false;
            }
            else
            {
                GrdSCGrn.Columns["ProcessType"].Visible = true;
                GrdSCGrn.Columns["JobcardNo"].Visible = true;
                GrdSCGrn.Columns["AdvisedQty"].Visible = true;
                GrdSCGrn.Columns["PurchaseUom"].Visible = false;
                GrdSCGrn.Columns["PurchaseNorms"].Visible = false;
                GrdSCGrn.Columns["Length"].Visible = false;
                GrdSCGrn.Columns["Width1"].Visible = false;
                GrdSCGrn.Columns["ThickNess"].Visible = false;
                GrdSCGrn.Columns["Density"].Visible = false;
                GrdSCGrn.Columns["Weight"].Visible = false;
                GrdSCGrn.Columns["RetitemCode"].HeaderText = "Return Item Code";
                GrdSCGrn.Columns["RetitemName"].HeaderText = "Return Item Name";
                GrdSCGrn.Columns["DC"].HeaderText = "DC";
                GrdSCGrn.Columns["LayOutNo"].Visible = false;
                GrdSCGrn.Columns["ShearingDcNo"].Visible = false;
                GrdSCGrn.Columns["Shearingdcdate"].Visible = false;

                TxtShearingDcNo.Visible = false;
                TxtShearingDcDate.Visible = false;
                lblShearing.Visible = false;
                lblShearingDate.Visible = false;
               // GrdSCGrn.Columns[20].Visible = true;

            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdIssueItem))
                {
                   // if ((GrdSCGrn.CurrentRow.Cells["WithOutProcess"].Value).ToString() == "With Process")
                    if ((GrdSCGrn.CurrentRow.Cells[0].Value).ToString() == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    {
                        WeightTotal();
                        if ((Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[21].Value) > 0) || (Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[13].Value) > 0))
                        {
                            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                            {
                                MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                                return;
                            }
                        }
                        else
                        {
                            Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[21].Value = Convert.ToDouble(TxtTotalWeightShearing.Text)).ToString();
                            Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[13].Value = Convert.ToDouble(TxtTotalWeightShearing.Text)).ToString();
                            if ( Convert.ToString( GrdSCGrn.CurrentRow.Cells[14].Value).ToString().ToUpper()  == "NOS")
                            {
                                double dcweight = 0.000, DcQty = 0.000, dcweight1=0.00;
                                dcweight=Convert.ToDouble(SW.SWGet_NameTwo("Weight","Tbl_SCDcDt","DesMemoNo",Convert.ToString( GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value).ToString() ,"Itemcode",GrdSCGrn.CurrentRow.Cells[4].Value.ToString()));
                                DcQty = Convert.ToDouble(SW.SWGet_NameTwo("POQuantity", "Tbl_SCDcDt", "DesMemoNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value).ToString(), "Itemcode", GrdSCGrn.CurrentRow.Cells[4].Value.ToString()));
                                dcweight1 = Convert.ToDouble(dcweight / DcQty);
                                GrdSCGrn.CurrentRow.Cells[10].Value = Math.Round((Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[21].Value) / Convert.ToDouble(dcweight1)),2);
                            }
                        }
                        InnerDataDel5(DtData5);
                        InnerDataDel6(DtData6);
                        string com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                        for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                        {
                            DRow5 = DtData5.NewRow();
                            DRow5["EntryNo"] = Convert.ToString(com);
                            DRow5["ItemCode"] = GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value;
                            DRow5["LayoutNo"] = GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value;
                            DRow5["ReceivedQty"] = GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value;
                            DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells[0].Value;
                            DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells[1].Value;
                            DRow5["UOM"] = GrdIssueItem.Rows[i].Cells[2].Value;
                            DRow5["ReqQty"] = GrdIssueItem.Rows[i].Cells[3].Value;
                            DRow5["Length"] = GrdIssueItem.Rows[i].Cells[4].Value;
                            DRow5["Width"] = GrdIssueItem.Rows[i].Cells[5].Value;
                            DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells[6].Value;
                            DRow5["Weight"] = GrdIssueItem.Rows[i].Cells[7].Value;
                            DRow5["StockType"] = GrdIssueItem.Rows[i].Cells[8].Value;
                            DRow5["RowNo"] = Convert.ToInt16(GrdSCGrn.CurrentRow.Index + 1);
                            DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                            DRow5["ShearingDcNo"] = GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value;
                            DtData5.Rows.Add(DRow5);
                            DtAllocate5 = DtData5;
                        }

                        if (TxtScrapCode.Text != "" || TxtDeviation.Text!="")
                        {
                            DRow6 = DtData6.NewRow();
                            DRow6["EntryNo"] = Convert.ToString(com);
                            DRow6["ItemCode"] = GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value;
                            DRow6["LayoutNo"] = GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value;
                            DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                            DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00" : TxtScrapWeight.Text;
                            DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.00" : TxtDeviation.Text;
                            DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                            DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                            DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                            DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00" : TxtTotalWeightShearing.Text;
                            DRow6["PType"] = "SC GRN";
                            DRow6["ShearingDcNo"] = GrdSCGrn.CurrentRow.Cells["ShearingDcNo"].Value;
                            DtData6.Rows.Add(DRow6);
                            DtAllocate6 = DtData6;
                        }

                        MainVisibleStatus("Enable");
                        GrpBox1.Visible = true;
                        GrpBox2.Visible = true;
                        GrpBox3.Visible = true;
                        GrpBoxDc.Visible = false;
                        GrbShearing.Visible = false;
                        GrdSCGrn.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        DTP3.Visible = true;
                        LblHelp1.Visible = false;
                        LblHelp2.Visible = false;
                        LblDate.Visible = false;

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value);
                        String LayoutNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value);

                        if ((DtData5.Rows[j - 1][0].ToString() == EntryNo) && DtData5.Rows[j - 1][1].ToString() == PartCode && DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel6(DataTable DT1)
        {
            try
            {
                String EntryNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value);
                        String LayoutNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value);

                        if ((DtData6.Rows[j - 1][0].ToString() == EntryNo) && DtData6.Rows[j - 1][1].ToString() == PartCode &&  DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo)
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelF25(DataTable DT1, String JobCardNo, String PartCode,string LayoutNo)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData5.Rows[j - 1][1].ToString() == PartCode) && (DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDelF26(DataTable DT1, String JobCardNo, String PartCode,string LayoutNo)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData6.Rows[j - 1][1].ToString() == PartCode) && (DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Enable");
            GrpBox1.Visible = true;
            GrpBox2.Visible = true;
            GrpBox3.Visible = true;
            GrpBoxDc.Visible = false;
            GrbShearing.Visible = false;
            GrdSCGrn.Visible = true;
            DTP1.Visible = true;
            DTP2.Visible = true;
            DTP3.Visible = true;
            LblHelp1.Visible = false;
            LblHelp2.Visible = false;
            LblDate.Visible = false;
        }

        private void WeightTotal()
        {
            double Weight = 0.00, Component = 0.00, CutBit = 0.00, Scrap = 0.00, Fg = 0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value) == "Finished")
                {
                    Fg += Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                }
            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.000000";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.000000";
            }

            TxtTotalWeightShearing.Text = Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.000000");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(TxtshearWeight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.000000");
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();
            Txtfgweight.Text = Fg.ToString();
            Txtscrap.Text = Convert.ToDouble(Scrap + Convert.ToDouble(TxtScrapWeight.Text)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if (Scrap > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + Fg + CutBit)) * 100, 6).ToString();
            }
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                 
                            Callsearch("InnerItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                            FrmV.ShowDialog(this);
            }
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode;
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {

                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    
                    Callsearch("InnerItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.ShowDialog(this);
                        
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }

            keyCode = (int)Keys.F2;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

                SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdIssueItem.Rows.Count > 0)
                {
                    String  PartCode,LayoutNo;
                    PartCode = Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value);
                    LayoutNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value);
                    SW.STRowDelete(GrdIssueItem);
                    InnerDataDelF25(DtData1, "", PartCode, LayoutNo);
                }
            }
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InnerItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    
                }
                e.Handled = true;
            }
        }

        private void InnerDataCheck(DataTable DataTab, String st)
        {
            try
            {

                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
                else if (st == "DtData6")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                } 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FillInnerGrid5(DataTable DataTab, string st)
        {
            try
            {
                if (GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value)) && (DtData5.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["StockType"].ToString();
                                double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;
                                weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString()));
                                if (DataTab.Rows[inti]["ReqQty"].ToString() == "")
                                {
                                    GrdIssueItem.Rows[intr].Cells[3].Value = "0.00";
                                }
                                IssQty = Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[3].Value);
                                //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                                Area = weight * IssQty;
                                GrdIssueItem.Rows[intr].Cells[7].Value = Area;

                                WeightCal();
                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdIssueItem);
                    }
                    else if (st == "DtData6")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData6.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value)) && (DtData6.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdSCGrn.CurrentRow.Cells["LayOutNo"].Value)))
                            {
                                TxtScrapCode.Text = DataTab.Rows[inti]["ScrapItemCode"].ToString();
                                TxtScrapItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                                TxtScrapWeight.Text = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                TxtDeviation.Text = DataTab.Rows[inti]["Deviation"].ToString();
                                intr += 1;
                            }
                        }
                    }
                    SW.SWRowHeaderNo(GrdIssueItem);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void WeightCal()
        {
            double Qty = 0.00;
            if (CmbGrnType.Text == "General")
            {

                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != "")
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
                    {
                        fweight = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value)));
                        Qty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                        GrdSCGrn.CurrentRow.Cells["Weight"].Value = fweight * Qty;
                    }
                }
            }
            else
            {
                double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[8].Value) == "Finished")
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                    {
                        string Item = GrdIssueItem.CurrentRow.Cells[0].Value.ToString();
                        string MainItem = SW.SWGet_Name("Itemcode", "tbl_Flowprocessdt", "RetItemCode", Item);
                        DataSet Dtitem = new DataSet();
                        DataTable Dt = new DataTable();
                        Dtitem = BL.SelectSCDcDS("", "GetBomItem", "", MainItem, "", "", "", "", Dt);
                        if (Dtitem.Tables[0].Rows.Count > 0)
                        {
                            for (int i = 0; i < Dtitem.Tables[0].Rows.Count; i++)
                            {
                                string BlankItem = Dtitem.Tables[0].Rows[i]["MaterialCode"].ToString();
                                Double Weit = Convert.ToDouble(Dtitem.Tables[0].Rows[i]["WeightQty"]);
                                weight = weight + Weit;
                            }
                        }
                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                        {
                            GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                        }
                        IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                        //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                        Area = weight * IssQty;
                        GrdIssueItem.CurrentRow.Cells[7].Value = Area;



                    }

                }
                else
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                    {
                        weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells[0].Value.ToString()));
                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                        {
                            GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                        }
                        IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                        //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                        Area = weight * IssQty;
                        GrdIssueItem.CurrentRow.Cells[7].Value = Area;
                    }
                    else
                    {
                        Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text));

                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value) == "")
                        {
                            GrdIssueItem.CurrentRow.Cells[3].Value = "0.00";
                        }
                        IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
                        //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;

                        SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells[4].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[5].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells[6].Value), out Area);
                        // Area = (Density * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value)) / 1000000;
                        GrdIssueItem.CurrentRow.Cells[7].Value = Area * IssQty;
                    }
                }


                WeightTotal();
                if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                {
                    TxtTotalWeightShearing.BackColor = Color.Red;
                }
                else
                {
                    TxtTotalWeightShearing.BackColor = Color.Green;
                }
            }
        }
        private void WeightCalNew()
        {
            double Length = 0.00, Width = 0.00, Thickness = 0.00, Density=0.00, Qty = 0.00, Weight=0.00;

            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != "")
            {
                Qty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ReceiveQty"].Value);
                Length = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["Length"].Value);
                Width = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["Width1"].Value);
                Thickness = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["ThickNess"].Value);
                Density = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells["Density"].Value);
                SW.MaterialWeightCalculation(Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value), Convert.ToDouble(Density), Convert.ToString(Length), Convert.ToString(Width), Convert.ToString(Thickness), out Weight);
              //  Weight = ((Length * Width * Thickness * Density) / 1000000) * Qty;
                if (Qty == 0)
                {
                    GrdSCGrn.CurrentRow.Cells["Weight"].Value = Weight * Qty;
                }
               
                  //  GrdSCGrn.CurrentRow.Cells["Weight"].Value = Weight * Qty;
              
                //string ItemCode=SW.SWGet_NameTwo("")

               //double Norms = 0;
               // if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "With Process" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "MSN" || Convert.ToString(GrdSCGrn.CurrentRow.Cells["ProcessType"].Value) == "PSN")
               // {
               //     Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwScDcDetails", "DesMemoNo", DS.Tables[0].Rows[i]["DcNo"].ToString(), "JobCardNo", Convert.ToString(GrdSCGrn.CurrentRow.Cells["JobcardNo"].Value), "IssueItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString()));
               // }
               // else
               // {
               //     Norms = 1;
               // }

               // double NCPB = 1;
               // NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BOMDt", "PartCode", partCode, "MaterialCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", ""));
               // if (NCPB == 0)
               // {
               //     NCPB = 1;
               // }

                //Weight(KGS)
            }
        }
        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 3 || GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6)
            {
                WeightCal();
            }
            WeightTotal();
        }

        private void TxtShearingDcNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("ShearingDcNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
            }
        }

        private void TxtShearingDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ShearingDcNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtShearingDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ShearingDcNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }
        private void DisplayInnerTable(String SCGrnNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
               DataSet DS = new DataSet();
               DS = BL.SelectSCGrn(SCGrnNo, "SelectShearingDt", "", "", "", "", "", TxtSSubContCode.Text, "");
              // DS = BL.SelectSCGrn(SCGrnNo, "SelectShearingDt", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    DataRow DRow5 = null;
                    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                    {
                        DRow5 = DtData5.NewRow();

                        DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                        DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                        DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                        DRow5["MaterialName"] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                        DRow5["UOM"] = DS.Tables[0].Rows[i]["UOM"].ToString();
                        DRow5["ReqQty"] = DS.Tables[0].Rows[i]["ReqQty"].ToString();
                        DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
                        DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
                        DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
                        DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
                        DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
                        DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
                        DRow5["SLNO"] = DS.Tables[0].Rows[i]["SLNO"].ToString();
                       // DRow5["ShearingDcNo"] = DS.Tables[0].Rows[i]["ShearingDcNo"].ToString();
                        DtData5.Rows.Add(DRow5);
                    }

                }
                DS = BL.SelectSCGrn(SCGrnNo, "SelectShearingDt1", "", "", "", "", "", TxtSSubContCode.Text, "");
               // DS = BL.SelectSCGrn(SCGrnNo, "SelectShearingDt1", "", "");
                row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    DataRow DRow5 = null;
                    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                    {
                        DRow5 = DtData6.NewRow();

                        DRow5["EntryNo"] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                        DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
                        DRow5["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
                        DRow5["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
                        DRow5["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
                        DRow5["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
                        DRow5["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
                        DRow5["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
                        DRow5["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
                        DRow5["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
                      //  DRow5["ShearingDcNo"] = DS.Tables[0].Rows[i]["ShearingDcNo"].ToString();
                        DtData6.Rows.Add(DRow5);
                    }

                }
        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
            FrmV.Show(this);
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtScrapWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtScrapCode.Text != "")
            {
               // SW.FlexAllowNumeric(TxtScrapWeight, e);
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.FlexAllowNumeric(TxtDeviation, e);
        }

        private void TxtScrapWeight_Validated(object sender, EventArgs e)
        {
            //if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.")
            //{
            //    TxtScrapWeight.Text = "0.000000";
            //}
            //double deviqty, olddeviqty;
            //olddeviqty = Convert.ToDouble(SW.SWGet_SumQtyTwo("ScrapWeight", "ShearingScrapDt", "EntryNo", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, "ItemCode", TxtShearingItemCode.Text));
            //olddeviqty = olddeviqty + Convert.ToDouble(SW.SWGet_SumQtyTwo("ScrapWeight", "viwShearingScrapWeightpnd", "ShearingDcNo", txtSheDCNO.Text, "ItemCode", TxtShearingItemCode.Text));
            //if (olddeviqty < Convert.ToDouble(TxtScrapWeight.Text))
            //{
            //    MessageBox.Show("Scrap Weight  should be greater than DC Scrap Weight  " + olddeviqty, SW.strCompanyName);
            //    TxtScrapWeight.Text = "0.000000";
            //}
            //Txtscrap.Text = TxtScrapWeight.Text;
            //WeightTotal();

            if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.")
            {
                TxtScrapWeight.Text = "0.000000";
            }
            double deviqty, olddeviqty;
            //olddeviqty = Convert.ToDouble(SW.SWGet_SumQtyTwo("ScrapWeight", "ShearingScrapDt", "EntryNo", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, "ItemCode", TxtShearingItemCode.Text));
            olddeviqty = Convert.ToDouble(TxtScrapWeight.Text);

            //olddeviqty = olddeviqty + Convert.ToDouble(SW.SWGet_SumQtyTwo("ScrapWeight", "viwShearingScrapWeightpnd", "ShearingDcNo", txtSheDCNO.Text, "ItemCode", TxtShearingItemCode.Text));
            if (olddeviqty < Convert.ToDouble(TxtScrapWeight.Text))
            {
                MessageBox.Show("Scrap Weight  should be greater than DC Scrap Weight  " + olddeviqty, SW.strCompanyName);
                TxtScrapWeight.Text = "0.000000";
            }
            Txtscrap.Text = TxtScrapWeight.Text;
            WeightTotal();
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.")
            {
                TxtDeviation.Text = "0.000000";
            }
            
            double deviqty, olddeviqty;
            olddeviqty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Deviation", "ShearingScrapDt", "EntryNo", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, "ItemCode", TxtShearingItemCode.Text));
            olddeviqty = olddeviqty + Convert.ToDouble(SW.SWGet_SumQtyTwo("Deviation", "viwShearingdeviationpnd", "ShearingDcNo", txtSheDCNO.Text, "ItemCode", TxtShearingItemCode.Text));
            if (olddeviqty < Convert.ToDouble(TxtDeviation.Text))
            {
                MessageBox.Show("Deviation Weight should be greater than DC Deviation Weight  "+olddeviqty, SW.strCompanyName);
                TxtDeviation.Text = "0.000000";
            }

            WeightTotal();
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void TxtShearingDcNo_TextChanged(object sender, EventArgs e)
        {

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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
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

        private void BtnGet1_Click(object sender, EventArgs e)
        {
            //GrdOperation.Rows.Count = 1;
            //DataSet DS = new DataSet();
            DataSet DS = BL.SelectSCGrn(TxtSGrnNo.Text, "Get", "", "", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, TxtSSubContCode.Text, TxtSItemCode.Text);
            GrdOperation.DataSource = DS.Tables[0];
            //if (DT.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DT.Rows.Count; i++)
            //    {
            //        GrdEditGateOutwars.Rows.Add();
            //        GrdEditGateOutwars[i + 1, 1] = DT.Rows[i]["OutwardNo"].ToString();
            //        GrdEditGateOutwars[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
            //        GrdEditGateOutwars[i + 1, 3] = DT.Rows[i]["Name"].ToString();
            //    }
            //    SW.SWRowHeaderNocomp(GridRelease);
            //}
        }

        private void TxtSSubContCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubContGrn");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSubContCode_TextChanged(object sender, EventArgs e)
        {
            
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubConItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubConItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubConItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSubContCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubContGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSubContCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubContGrn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (CmbGrnType.Text == "NPD")
            {
                if (GrdDc.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("DcNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.ShowDialog(this);
                }
            }


        }

        private void GrdDc_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
            {
                if (GrdDc.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("DcNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
            }
        }

        private void GrdDc_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
            {
                if (GrdDc.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("DcNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.ShowDialog(this);
                }
            }

        }

        private void GrdDc_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (CmbGrnType.Text == "NPD" || CmbGrnType.Text == "Tool")
            {
                if (GrdDc.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("DcNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            groupBox4.Visible = false;
        }

        private void GrdSCGrn_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (GrdSCGrn.CurrentCell.ColumnIndex == 25)
            {
                groupBox4.Visible = true;

            }
        }
        private void InnerDataDelTray(DataTable DT7)
        {
            try
            {
                String DesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;

                j = DT7.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtTrayJobcardNo.Text;
                        String PartCode = TxPartNo.Text;
                        String ReturnItemCode = TxtReturnItem.Text;


                        if ((DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) &
                            (DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == ReturnItemCode))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        else if (DtData7.Rows[j - 1]["JobCardNo"].ToString() == "")
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnpacDet_Click(object sender, EventArgs e)
        {
            
        }

        private void BtnPacCancel_Click(object sender, EventArgs e)
        {

           
        }

        private void GrdTray1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void InnerDataDelF2OTray(DataTable DT7, String JobCardNo, String PartCode)
        {
            try
            {
                String VntDesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT7.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DT7 == DtData7)
                        {
                            if ((DtData7.Rows[j - 1]["SCGrnNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo))
                                && (DtData7.Rows[j - 1]["SCGrnNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == PartCode)))
                            {
                                DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                            }
                        }
                        else if (DT7 == DtData7)
                        {
                            if ((DtData7.Rows[j - 1]["SCGrnNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo))
                               && (DtData7.Rows[j - 1]["SCGrnNo"].ToString() == VntDesMemoNo & (DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == PartCode)))
                            {
                                DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                            }
                        }
                        j -= 1;
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnpacDet_Click_1(object sender, EventArgs e)
        {
            try
            {

                for (int i = 0; i < GrdTray1.RowCount; i++)
                {
                    if (Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == null)
                    {
                        if (Convert.ToDouble(GrdTray1.Rows[i].Cells[2].Value) > 0.00)
                        {
                            MessageBox.Show("Quantity should not be empty in Row No::" + (i + 1), SW.strCompanyName);
                            return;
                        }
                    }
                }

                //double qty = Convert.ToDouble(GrdSCGrn.CurrentRow.Cells[10].Value);
                double count = 0.0;
                double a = 0.0;

                for (int i = 0; i < GrdTray1.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdTray1.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Tray Code should not be empty", SW.strCompanyName);
                        GrdTray1.Rows[i].Cells[2].Value = 0.00;
                        GrdTray1.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdTray1.Rows[i].Cells[2].Value);
                        a = a + count;
                        TxtTrayTotal.Text = a.ToString();
                    }
                }

                //if (qty == a)
                //{
                    InnerDataDelTray(DtData7);
                    String RetItemCode, RetItemName;
                    int count1 = GrdTray1.RowCount;

                    for (int i = 0; i < GrdTray1.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                        DRow7 = DtData7.NewRow();
                        DRow7["SCGrnNo"] = Convert.ToString(com);
                        DRow7["JobCardNo"] = TxtTrayJobcardNo.Text;
                        // DRow7["ItemCode"] = TxPartNo.Text;
                        DRow7["ReturnItemCode"] = TxtReturnItem.Text;
                        DRow7["TrayCode"] = Convert.ToString(GrdTray1.Rows[i].Cells[0].Value);
                        DRow7["TrayName"] = Convert.ToString(GrdTray1.Rows[i].Cells[1].Value);
                        DRow7["Qty"] = Convert.ToString(GrdTray1.Rows[i].Cells[2].Value);
                        DRow7["SINO"] = Convert.ToInt32(i + 1);
                        DRow7["RowNo"] = Convert.ToInt32(GrdTray1.CurrentCell.RowIndex) + 1;
                        DtData7.Rows.Add(DRow7);
                        DtAllocate7 = DtData7;
                    }
                    MainVisibleStatus("Enable");
                    TrayDetails.Visible = false;
                //}
                //else
                //{
                //    MessageBox.Show("Total Quantity mismatch with  Quantity::" + qty, SW.strCompanyName);
                //}
                ChkTray.Checked = false;
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPacCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                TrayDetails.Visible = false;
                GrdTray1.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                // GrpBoxOp.Visible = true;
                DTP1.Visible = true;

                DTP3.Visible = true;
                LblHelp1.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdTray1.Rows.Clear();
                ChkTray.Checked = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdTray1.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Tray");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_KeyDown_1(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdTray1, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdTray1.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Tray");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);

                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, TrayCode;
                    JobCardNo = TxtTrayJobcardNo.Text;
                    PartCode = TxtReturnItem.Text;
                    TrayCode = Convert.ToString(GrdTray1.CurrentRow.Cells[0].Value);
                    if ((GrdTray1.Rows.Count - 2) == GrdTray1.CurrentRow.Index)
                    {
                        if (!GrdTray1.CurrentRow.IsNewRow)
                        {
                            if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdTray1.Rows.Remove(GrdTray1.CurrentRow);
                                InnerDataDelF2OTray(DtData7, JobCardNo, PartCode);
                            }
                            else
                            {
                                return;
                            }
                        }
                    }


                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTray1.Rows.Insert(GrdTray1.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdTray1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTray1_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdTray1.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Tray");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGrn");
                        FrmV.Show(this);

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkTray_CheckedChanged(object sender, EventArgs e)
        {
          /*  if (txtGateInwardNo.Text != "" && GrdSCGrn.Rows.Count > 1)
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells["RetitemCode"].Value) != "")
                {
                    if (ChkTray.Checked == true)
                    {
                        MainVisibleStatus("Disable");
                        TxtTrayJobcardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["JobcardNo"].Value);
                        TxPartNo.Text = Convert.ToString(GrdPODetails.Rows[GrdPODetails.CurrentRow.Index].Cells["ItemCode"].Value);
                        TxtReturnItem.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells["RetitemCode"].Value);


                        TrayDetails.Left = (this.Width / 2) - (TrayDetails.Width / 2);
                        TrayDetails.Top = (this.Height / 3) - (TrayDetails.Height / 3);
                        if (DtData7.Rows.Count >= 1)
                        {
                            int j = 0;
                            j = DtData7.Rows.Count;
                            if ((j > 0))
                            {
                                while ((j > 0))
                                {
                                    if ((//DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtTrayJobcardNo.Text &&
                                        DtData7.Rows[j - 1]["ReturnItemCode"].ToString() == TxtReturnItem.Text &&
                                        DtData7.Rows[j - 1]["RowNo"].ToString() == row.ToString()))
                                    {

                                        FillInnerGridTray(DtData7, "DtData7");
                                        j -= DtData7.Rows.Count;
                                    }
                                    j -= 1;
                                }
                            }

                        }




                        if (DtData7.Rows.Count >= 1)
                        {
                            int j = 0;
                            j = DtData7.Rows.Count;
                            if ((j > 0))
                            {
                                while ((j > 0))
                                {
                                    if ((//DtData7.Rows[j - 1]["JobCardNo"].ToString() == TxtJobcardNo.Text &&
                                        DtData7.Rows[j - 1]["SCGrnNo"].ToString() == TxtScgrn.Text
                                        ))
                                    {

                                        FillInnerGridTray(DtData7, "DtData7");
                                        j -= DtData7.Rows.Count;
                                    }
                                    j -= 1;
                                }
                            }

                        }
                        TxtScgrn.Text = TxtSCGrnNo.Text;
                        MainVisibleStatus("Disable");
                        TrayDetails.Visible = true;
                        TrayDetails.BringToFront();

                    }
                    else
                    {

                        TrayDetails.Visible = false;
                        TrayDetails.SendToBack();
                    }
                }
            }
            else
            {
                MessageBox.Show("Grid Shouldn't be Empty");
                ChkTray.Checked = false;
                return;
            } */
            

        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            MainVisibleStatus("Disable");
            TxtScgrn.Text = TxtSCGrnNo.Text;
            MainVisibleStatus("Disable");
            TrayDetails.Visible = true;
            TrayDetails.BringToFront();
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FillGet();
        }

        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\SubGrn.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_ScGrnHd.SCGrnNo} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + TxtSCGrnNo.Text + "/" + TxtAccYear.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Subcontractor GRN", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Subcontractor GRN";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));

                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }

        private void GrbShearing_Enter(object sender, EventArgs e)
        {

        }

        private void label46_Click(object sender, EventArgs e)
        {

        }

        
    }
}
