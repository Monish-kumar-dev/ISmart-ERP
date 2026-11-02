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

namespace SWOT_MFG
{
    public partial class FrmMatIssue : Form
    {
       // SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, ErrorResult,IssueType;
        DataTable DtData1 = new DataTable();
        DataTable DtDatalot = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtDataReq = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable D1 = new DataTable();
        DataRow DRow1, DRow72;
        DataTable DtAllocate72 = new DataTable();
        Boolean ChkStFlag = true;
        DataTable DtData72 = new DataTable();
    
        String FlwproItemCheck = "";
        String MainInternalWo = "";
        DataTable DtGrdF = new DataTable();
        DataTable DtInn = new DataTable();
        public FrmMatIssue()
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

        private void FrmMatIssue_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Material Issue");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWDatePicker(this);
                SW.SWGridColor(GrdMatIssue);
                SW.SWGridColor(GrdIssueItem);
                SW.SWGridColor(GrdOperation);
                GrdMatIssue.Enabled = true;
                SW.SWRowHeaderNo(GrdMatIssue);
                SW.SWRowHeaderNo(GrdIssueItem);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWFormButtonStatus(this, "");

                DtData1.Columns.Add(new DataColumn("IssueNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("GroupCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("GroupName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IssueType", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StockQuantity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IssueQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ExpQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Scrap", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EndBit", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SystemIP", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BulkStock", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BulkIssueQty", typeof(string)));


                DtDatalot.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtDatalot.Columns.Add(new DataColumn("LotNo", typeof(string)));
                DtDatalot.Columns.Add(new DataColumn("LotQty", typeof(Double)));
                DtDatalot.Columns.Add(new DataColumn("BarCode", typeof(String)));
                DtDatalot.Columns.Add(new DataColumn("ScannedBarcode", typeof(String)));
                DtDatalot.Columns.Add(new DataColumn("ReceivedQty", typeof(Double)));
                DtDatalot.Columns.Add(new DataColumn("PartCode", typeof(string)));

                DtData72.Columns.Add(new DataColumn("IssueNo", typeof(string)));
                DtData72.Columns.Add(new DataColumn("ReqNo", typeof(string)));
                DtData72.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData72.Columns.Add(new DataColumn("Length", typeof(string)));
                DtData72.Columns.Add(new DataColumn("Width", typeof(string)));
                DtData72.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData72.Columns.Add(new DataColumn("IssueQty", typeof(string)));
                DtData72.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData72.Columns.Add(new DataColumn("RowNo", typeof(int)));

                //FillGrid();

                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}

                IssueType = "Against Request";
                CmbIssueType.Text = IssueType;
                TxtLocationCode.Focus();
                CodeGen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.MatIssSelect("FillGrid", TxtSGrnNo.Text, TxtSJobCard.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear, MdlAuto.SystemIP);

            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                GrdOperation.Refresh();
            }


            //int row = DTFill.Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["IssueNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DTFill.Rows[i]["RequestNo"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["ItemCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DTFill.Rows[i]["ItemName"].ToString();
            //        GrdOperation.Rows[i].Cells[4].Value = DTFill.Rows[i]["LocationCode"].ToString();
            //        GrdOperation.Rows[i].Cells[5].Value = DTFill.Rows[i]["LocationName"].ToString();                    
            //    }
            //}
        }

        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.MatIssSelect("FillShow", TxtSGrnNo.Text, TxtSJobCard.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear,MdlAuto.SystemIP);


            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                GrdOperation.Refresh();
            }



            //int row = DTFill.Rows.Count;
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["IssueNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DTFill.Rows[i]["RequestNo"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["ItemCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = DTFill.Rows[i]["ItemName"].ToString();
            //        GrdOperation.Rows[i].Cells[4].Value = DTFill.Rows[i]["LocationCode"].ToString();
            //        GrdOperation.Rows[i].Cells[5].Value = DTFill.Rows[i]["LocationName"].ToString();                    
            //    }
            //}
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        TxtAccYear.Text = MdlAuto.StrAccYearNew;
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatIssHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtIssueNo.Text ="MI"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtIssueDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                        if (SW.SWValidateDate(Convert.ToDateTime(TxtIssueDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtIssueDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatIssHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtIssueNo.Text ="MI"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                    DeleteTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void DeleteTable(String Type)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DtInsert = BL.MatIssSelect(Type, GrdOperation.CurrentRow.Cells[0].Value.ToString(), "", "", "", "", "", "", MdlAuto.SystemIP);             
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                FillGrid();
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
            string com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("IssueNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("PndQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("MatLength", typeof(string)));
            DtData.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData.Columns.Add(new DataColumn("Density", typeof(string)));
            DtData.Columns.Add(new DataColumn("SurfaceArea", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqFor", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(string)));

            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdMatIssue.Rows[i].Cells[7].Value) != "0.00" )
                {
                DRow = DtData.NewRow();
                DRow["IssueNo"] = Convert.ToString(com);
                DRow["JobCardNo"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value);
                DRow["JobCardDate"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[1].Value);
                DRow["Type"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[2].Value);
                DRow["ItemCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value);
                DRow["StockQty"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[6].Value);
                DRow["PndQty"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[7].Value);
                DRow["Quantity"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[8].Value);
                DRow["Uom"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[9].Value);
                DRow["MatLength"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[10].Value);
                DRow["Width"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[11].Value);
                DRow["Thickness"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[12].Value);
                DRow["Density"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[13].Value);
                DRow["SurfaceArea"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[14].Value);
                DRow["ReqFor"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[15].Value);
                DRow["Remarks"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[17].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                }
            }

            String sChkEndBitFlag;
            if (ChkEndBit.Checked == true)
            {
                sChkEndBitFlag = "1";
            }
            else
            {
                sChkEndBitFlag = "0";
            }
            DtAllocate1 = DtData1;
            DtAllocate72 = DtData72;
            DtInsert = BL.MatIss(com.ToString(), TxtIssueDt.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtReqNo.Text, TxtReqDt.Text, sChkEndBitFlag, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1,
            TxtLocationCode.Text, IssueType, MdlAuto.SystemIP, DtAllocate2, DtAllocate72);
         
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            //FillGrid();
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Issue No  : " + TxtIssueNo.Text.Substring(3) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\MaterialIssue.rpt", ("({Tbl_MatIssHd.IssueNo} = '") + com + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                
                DtData1.Rows.Clear();
                DtDatalot.Rows.Clear();
                GrdIssueItem.Rows.Clear();
                GrdMatIssue.Rows.Clear();
                GrdLot.Rows.Clear();
                SW.SWCntrlsClear(this);                
                SW.SetFunctionalrights("Stores", "Material Issue");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                IssueType = "Against Request";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                CmbIssueType.Enabled = true;       
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
      
        private void TxtIssno_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtIssueNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_MatIssHd", "IssueNo",TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtIssueNo.Text = "";
                            TxtIssueNo.Focus();
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
      
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MaterialIss":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "MaterialIss", "MaterialIss",TxtSItemCode.Text, TxtSJobCard.Text , TxtSLocCode.Text, MdlAuto.StrAccYear, TxtFrom.Text , TxtTo.Text, "", "", "");
                        break;
                    //case "MaterialIss":
                    //    if (!string.IsNullOrEmpty(TxtSItemCode.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("Select distinct A.IssueNo,A.IssueDate,A.RequestNo,A.RequestDate,B.ItemCode,C.ItemName from Tbl_MatIssHd A,
                    //        Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo=B.IssueNo and B.ItemCode = C.ItemCode
                    //        and B.ItemCode = '" + TxtSItemCode.Text + "' and B.JobCardNo='" + TxtSJobCard.Text + "' and a.LocationCode='" + TxtSLocCode.Text + "' and 
                    //            A.AccYear='" + MdlAuto.StrAccYear + "' and A.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MaterialIss", "A.IssueNo", "A.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "A.RequestNo", "Request No", "A.RequestDate", "Request Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSItemCode.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("Select distinct A.IssueNo,A.IssueDate,A.RequestNo,A.RequestDate,B.ItemCode,C.ItemName from Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo=B.IssueNo and B.ItemCode = C.ItemCode and B.ItemCode = '" + TxtSItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtSLocCode.Text + "' and A.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MaterialIss", "A.IssueNo", "A.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "A.RequestNo", "Request No", "A.RequestDate", "Request Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSItemCode.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("Select distinct A.IssueNo,A.IssueDate,A.RequestNo,A.RequestDate,B.ItemCode,C.ItemName from Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo=B.IssueNo and B.ItemCode = C.ItemCode and B.JobCardNo='" + TxtSJobCard.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtSLocCode.Text + "' and A.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MaterialIss", "A.IssueNo", "A.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "A.RequestNo", "Request No", "A.RequestDate", "Request Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSItemCode.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("Select distinct A.IssueNo,A.IssueDate,A.RequestNo,A.RequestDate,B.ItemCode,C.ItemName from Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo=B.IssueNo and B.ItemCode = C.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtSLocCode.Text + "' and A.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MaterialIss", "A.IssueNo", "A.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "A.RequestNo", "Request No", "A.RequestDate", "Request Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "SLocation":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "SLocation", "SLocation", "", "", "", "", "", "", "", "", "");
                        break;
                    //case "SLocation":
                    //    SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_MatIssHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Requisition":
                        //if (TxtLocationCode.Text != "" && IssueType == "Against Request")
                        if (CmbIssueType.Text == "Against Request")
                        {
                            string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                            string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                                        
                            if (Sch == "1")
                            {
                                if (SubAssmlyIssue == "Yes")
                                {
                                    SW.SWComSearch("USPS_MatIssueCallsearch", "RequisitionAgainstRequestDisAss", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, MdlAuto.CompanyName, "", "", "", "", "", "");
                                }
                                else
                                {
                                    SW.SWComSearch("USPS_MatIssueCallsearch", "RequisitionAgainstRequestDis", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                                }
                            }
                            else
                            {
                                if (SubAssmlyIssue == "Yes")
                                {
                                    SW.SWComSearch("USPS_MatIssueCallsearch", "RequisitionAgainstRequestAss", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                                }
                                else
                                {
                                    SW.SWComSearch("USPS_MatIssueCallsearch", "RequisitionAgainstRequest", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                                }
                            }
                        }
                        //else if (TxtLocationCode.Text != "" && IssueType == "Against Return")
                        else if (CmbIssueType.Text == "Against Return")
                        {
                            SW.SWComSearch("USPS_MatIssueCallsearch", "RequisitionAgainstReturn", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("USPS_MatIssueCallsearch", "Requisition", "Requisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        }

                        break;

                    //case "Requisition":
                    //    if (TxtLocationCode.Text != "" && IssueType == "Against Request")
                    //    {
                    //      //SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.JobCardNo,b.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_MatReqHd a,Tbl_MatReqDt b,Tbl_ItemHd d where  a.ReqNo=b.ReqNo  and  a.AccYear='" + MdlAuto.StrAccYear + "'  and b.ItemCode=d.ItemCode and b.JobCardno+b.ItemCode in (select a.JobCardNo+a.ItemCode  from ViwJobCard a,ViwMatReqIssInnerPnd b where a.SubAssJobCardNo=b.JobCardno) and b.ReqFor in('InHouse','Both') and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.ReqNo", "a.ReqDt", this, "where", "Requisition No", "Requisition Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Product Code", "d.ItemName", "Product Name", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                    //       //SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.JobCardNo,b.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_MatReqHd a,Tbl_MatReqDt b,Tbl_ItemHd d where  a.ReqNo=b.ReqNo  and  a.AccYear='" + MdlAuto.StrAccYear + "'  and b.ItemCode=d.ItemCode and b.JobCardno+b.ItemCode in (select a.SubAssJobCardNo+a.SubItemCode  from ViwJobCard a,ViwMatReqIssInnerPnd b where a.SubAssJobCardNo=b.JobCardno) and b.ReqFor in('InHouse','Both') and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.ReqNo", "a.ReqDt", this, "where", "Requisition No", "Requisition Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Product Code", "d.ItemName", "Product Name", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                    //        SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.JobCardNo,b.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_MatReqHd a,Tbl_MatReqDt b,
                    //        Tbl_ItemHd d,(select a.SubAssJobCardNo,a.SubItemCode  from ViwJobCard a,ViwMatReqIssInnerPnd b where a.SubAssJobCardNo=b.JobCardno) e where  a.ReqNo=b.ReqNo  and  
                    //        a.AccYear='" + MdlAuto.StrAccYear + "'  and b.ItemCode=d.ItemCode and e.SubAssJobCardNo=b.JobCardno and b.ItemCode=e.SubItemCode 
                    //        and b.ReqFor in('InHouse','Both') and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.ReqNo", "a.ReqDt", this, 
                    //        "where", "Requisition No", "Requisition Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Product Code", "d.ItemName", "Product Name", "d.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                    //    }
                    //    else if (TxtLocationCode.Text != "" && IssueType == "Against Return")
                    //    {
                    //        SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.JobCardNo,b.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_MatReqHd a,Tbl_MatReqDt b,Tbl_ItemHd d, (select a.JobCardNo,a.ItemCode  from ViwJobCard a,ViwMatReqIssReturnPnd b where a.SubAssJobCardNo=b.JobCardno)e where  a.ReqNo=b.ReqNo and b.ItemCode=d.ItemCode   and  a.AccYear='" + MdlAuto.StrAccYear + "'  and b.JobCardno=e.JobCardNo and e.ItemCode=b.ItemCode  and b.ReqFor in('InHouse','Both') and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.ReqNo", "a.ReqDt", this, "where", "Requisition No", "Requisition Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Product Code", "d.ItemName", "Product Name", "d.CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                    //       //SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.JobCardNo,b.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_MatReqHd a,Tbl_MatReqDt b,Tbl_ItemHd d where  a.ReqNo=b.ReqNo and b.ItemCode=d.ItemCode   and  a.AccYear='" + MdlAuto.StrAccYear + "'  and b.JobCardno+b.ItemCode in (select a.JobCardNo+a.ItemCode  from ViwJobCard a,ViwMatReqIssReturnPnd b where a.SubAssJobCardNo=b.JobCardno) and b.ReqFor in('InHouse','Both') and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.ReqNo", "a.ReqDt", this, "where", "Requisition No", "Requisition Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Product Code", "d.ItemName", "Product Name", "d.CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                    //    }
                    //    else
                    //    {
                    //        //SW.SWComSearch("Select distinct a.RequestNo,a.RequestDate from Tbl_ShearingReqHd a where a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.RequestNo", "a.RequestDate", this, "where", "Requisition No", "Requisition Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        SW.SWComSearch("Select distinct a.RequestNo,b.RequestDate,b.Type from ViwShReqIssPnd a,Tbl_ShearingReqHd b where a.RequestNo=b.RequestNo and b.AccYear='" + MdlAuto.StrAccYear + "' and b.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.RequestNo", "b.RequestDate", this, "where", "Requisition No", "Requisition Date", "Desc", "b.Type", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;


                    case "ProcessRequisition":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "ProcessRequisition", "ProcessRequisition", MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "Location":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "Location", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    //case "Location":
                    //    SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "SItem":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "SItem", "SItem", TxtSLocCode.Text, TxtSJobCard.Text, TxtSGrnNo.Text, TxtFrom.Text, TxtTo.Text , "", "", "", "");
                        break;
                    case "ChildItem":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "ChildItem", "ChildItem", TxtSLocCode.Text, TxtSJobCard.Text, TxtSGrnNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                        
                    //case "SItem":
                    //    if (!string.IsNullOrEmpty(TxtSGrnNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatIssDt A,Tbl_ItemHd B,Tbl_MatIssHd C
                    //where A.ItemCode = B.ItemCode and C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and A.JobCardNo = '" + TxtSJobCard.Text + "' and A.IssueNo = '" + TxtSGrnNo.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSGrnNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatIssDt A,Tbl_ItemHd B,Tbl_MatIssHd C where A.ItemCode = B.ItemCode and C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and A.IssueNo = '" + TxtSGrnNo.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSGrnNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatIssDt A,Tbl_ItemHd B,Tbl_MatIssHd C where A.ItemCode = B.ItemCode and C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and A.JobCardNo = '" + TxtSJobCard.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSGrnNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatIssDt A,Tbl_ItemHd B,Tbl_MatIssHd C where A.ItemCode = B.ItemCode and C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "SJobCard":
                        SW.SWComSearch("USPS_MatIssueCallsearch", "SJobCard", "SJobCard", TxtSLocCode.Text, TxtSGrnNo.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        //if (!string.IsNullOrEmpty(TxtSGrnNo.Text) && !string.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobCardNo,A.JobCardDate FROM Tbl_MatIssDt A,Tbl_MatIssHd C where C.LocationCode = '" + TxtSLocCode.Text + "'
                        //    and A.IssueNo = C.IssueNo and C.IssueNo = '" + TxtSGrnNo.Text + "' and A.ItemCode = '" + TxtSItemCode.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSGrnNo.Text) && string.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobCardNo,A.JobCardDate FROM Tbl_MatIssDt A,Tbl_MatIssHd C where C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and C.IssueNo = '" + TxtSGrnNo.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSGrnNo.Text) && !string.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobCardNo,A.JobCardDate FROM Tbl_MatIssDt A,Tbl_MatIssHd C where C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and A.ItemCode = '" + TxtSItemCode.Text + "' and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSGrnNo.Text) && string.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobCardNo,A.JobCardDate FROM Tbl_MatIssDt A,Tbl_MatIssHd C where C.LocationCode = '" + TxtSLocCode.Text + "' and A.IssueNo = C.IssueNo and C.IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "A.JobCardNo", "A.JobCardDate", this, "where", "JobCard No", "JobCard Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MaterialIss":                   
                    TxtSGrnNo.Text = FrmViewNew.listvar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtReqNo.Focus();                    
                    break;

                case "SJobCard":
                    TxtSJobCard.Text = FrmViewNew.listvar;
                    break;

                case "SItem":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "ChildItem":
                    //TxtSItemCode.Text = FrmViewNew.listvar;
                    textBox1.Text = FrmViewNew.listvar;
                    break;

                case "SLocation":
                    TxtSLocCode.Text = FrmViewNew.listvar;
                    TxtSLocName.Text = FrmViewNew.ListSubVar;
                    break;


                case "Requisition":
                    string sp = FrmViewNew.listvar;
                    TxtReqNo.Text = FrmViewNew.listvar;
                    TxtReqDt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");


                    if (CmbIssueType.Text == "RM Conversion Request")
                    {
                        IssueType = "Shearing Request";
                    }
                    if (IssueType == "Against Request") // Against Return
                    {
                        DisplayMatreqDtTable("SelectDt", FrmViewNew.listvar);
                        DisplayMatreqInnerTable("SelectInn", FrmViewNew.listvar);
                    }
                    else if (IssueType == "Against Return")
                    {
                        DisplayMatreqDtTable("SelectDtReturn", FrmViewNew.listvar);
                        DisplayMatreqInnerTable("SelectInnReturn", FrmViewNew.listvar);
                    }
                    else
                    {
                        DisplayMatreqDtTableNew("SelectDtNew", FrmViewNew.listvar);
                        //DisplayMatreqInnerTableNew("SelectInnNew", FrmViewNew.listvar);
                    }                  
                    break;


                case "ProcessRequisition":
                    string sp1 = FrmViewNew.listvar;
                    TxtReqNo.Text = FrmViewNew.listvar;
                    TxtReqDt.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    DisplayMatreqDtTable1("SelectDt1", FrmViewNew.listvar);
                    DisplayMatreqInnerTable1("SelectInn1", FrmViewNew.listvar);
                    break;   
            }
        }

        public void DisplayMatreqInnerTable(string FlagType, string ReqNo)
        {
            try
            {
                //newly added HEMADEVI A
                string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                  string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                if (IssueSc == "Yes")
                {
                    if (FlwproItemCheck == "Subcontractor")
                    {
                        String MainInternalWo = "";
                        MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                        DtGrdF = BL.MatReqselect("ToolMainPartSCDC", ReqNo, MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                        if (DtGrdF.Rows.Count > 0)
                        {
                            DtDataReq = BL.MatReqselect("SelectInnProjFlow", ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                        }
                        else
                        {
                            DtDataReq = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                        }
                    }
                    else
                    {
                        DtDataReq = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                    }
                }
                else if (SubAssmlyIssue == "Yes")
                {
                    DtDataReq = BL.MatReqselect("SelectInnSubAssly", ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                }

                //newly added HEMADEVI A

                //-------
                else
                {
                    DtDataReq = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayMatreqInnerTableNew(string FlagType, string ReqNo)
        {
            try
            {
                DtDataReq = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayMatreqDtTable(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtGrd = new DataTable();
                string Sch = SW.SWGet_Name("LocationBased", "Tbl_StoresSettingScreen", "1", "1");
                //newly added HEMADEVI A
                FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                if (Sch == "1")
                {
                    //newly added HEMADEVI A
                    if (IssueSc == "Yes")
                    {
                        if (FlwproItemCheck == "Subcontractor")
                        {

                            MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                            DtGrdF = BL.MatReqselect("ToolMainPartSCDC", ReqNo, MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                            if (DtGrdF.Rows.Count > 0)
                            {
                                DtGrd = BL.MatReqselect("ToolMainPartSCDCN", ReqNo, MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                            }
                            else
                            {
                                DtGrd = BL.MatReqselect("SelectDtSC", ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                            }
                        }
                        else
                        {
                            DtGrd = BL.MatReqselect("SelectDtSC", ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                        }

                    }
                    else
                    {
                        DtGrd = BL.MatReqselect("SelectDtSC", ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                    }
                    //newly added HEMADEVI A
                }

                else
                {
                    DtGrd = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
                }


                if (DtGrd.Rows.Count > 0)
                {
                    GrdMatIssue.Rows.Clear();
                    for (int i = 0; i < DtGrd.Rows.Count; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobCardNo"].ToString();
                        if (Convert.ToString(DtGrd.Rows[i]["JobCardDate"]) == "")
                        {
                            GrdMatIssue.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GrdMatIssue.Rows[i].Cells[1].Value = (Convert.ToDateTime(DtGrd.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy"));
                        }

                        GrdMatIssue.Rows[i].Cells[2].Value = DtGrd.Rows[i]["Type"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DtGrd.Rows[i]["ItemCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdMatIssue.Rows[i].Cells[5].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdMatIssue.Rows[i].Cells[8].Value = DtGrd.Rows[i]["Qty"].ToString();
                        GrdMatIssue.Rows[i].Cells[9].Value = DtGrd.Rows[i]["UOM"].ToString();
                        //GrdMatIssue.Rows[i].Cells[7].Value = DtGrd.Rows[i]["PartType"].ToString();
                        GrdMatIssue.Rows[i].Cells[10].Value = DtGrd.Rows[i]["ReqFor"].ToString();
                        GrdMatIssue.Rows[i].Cells[12].Value = DtGrd.Rows[i]["Remarks"].ToString();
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
        public void DisplayMatreqDtTableNew(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtGrd = new DataTable();
                DtGrd = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);

                string CustomerCode = "";
                string ReqType = SW.SWGet_Name("Type", "Tbl_ShearingReqHd", "RequestNo", ReqNo.ToString());
                if (ReqType == "Labour")
                {
                    CustomerCode = SW.SWGet_Name("CustCode", "Tbl_ShearingReqHd", "RequestNo", ReqNo.ToString());
                }

                if (DtGrd.Rows.Count > 0)
                {
                    GrdMatIssue.Rows.Clear();
                    for (int i = 0; i < DtGrd.Rows.Count; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Columns[0].Visible = false;
                        GrdMatIssue.Columns[1].Visible = false;
                        GrdMatIssue.Columns[15].Visible = false;
                        GrdMatIssue.Columns[8].ReadOnly = false;
                        GrdMatIssue.Columns[8].HeaderText = "Issue Qty";
                        //GrdMatIssue.Rows[i].Cells[2].Value = DtGrd.Rows[i]["Type"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DtGrd.Rows[i]["MatCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[5].Value = DtGrd.Rows[i]["MatName"].ToString();
                        if (ReqType == "Labour")
                        {
                            GrdMatIssue.Rows[i].Cells[6].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_CustItemStock", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString(),"CustCode",CustomerCode.ToString());
                        }
                        else
                        {

                           // GrdMaterial.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_NameTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmViewNew.listvar, "LocationCode", TxtLocationCode.Text);
                                
                            //GrdMatIssue.Rows[i].Cells[5].Value = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                            GrdMatIssue.Rows[i].Cells[6].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString(), "LocationCode", TxtLocationCode.Text);
                        }
                        GrdMatIssue.Rows[i].Cells[7].Value = DtGrd.Rows[i]["PndQty"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value ="0.00";
                        GrdMatIssue.Rows[i].Cells[8].ReadOnly = false;
                        GrdMatIssue.Rows[i].Cells[9].Value = DtGrd.Rows[i]["Uom"].ToString();
                        GrdMatIssue.Rows[i].Cells[10].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[11].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[12].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[13].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        double Length, Width, Thickness, Density, IssQty, Area;
                        Area = 0.00;
                        Length = Convert.ToDouble(SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Width = Convert.ToDouble(SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Thickness = Convert.ToDouble(SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        IssQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[7].Value);
                        Area = Length * Width * Thickness * Density * IssQty;
                        GrdMatIssue.Rows[i].Cells[14].Value = Area;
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
   
        private void TxtReqno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if (((int)e.KeyCode == keyCode) && e.KeyCode != Keys.Escape)
                    {
                        if (CmbIssueType.Text != "Process Request")
                        {
                            Callsearch("Requisition");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("ProcessRequisition");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                            FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbIssueType.Text != "Process Request")
                    {
                        Callsearch("Requisition");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("ProcessRequisition");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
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

        private void TxtReqno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls3, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbIssueType.Text != "Process Request")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Requisition");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("ProcessRequisition");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssDt_KeyPress(object sender, KeyPressEventArgs e)
        {
          

                //e.Handled = true;
                try
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtIssueDt);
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
       
        private void TxtIssDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtIssDt_Leave(object sender, EventArgs e)
        {

           
         
          
        //    try
        //    {
        //        LblDate.Visible = false;
        //        if (TxtIssueDt.Text != "")
        //        {
        //            if (TxtIssueDt.TextLength < 10)
        //            {
        //                SW.IsDate(TxtIssueDt.Text);
        //                TxtIssueDt.Clear();
        //                TxtIssueDt.Focus();
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void TxtReqDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Dtp2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtReqDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtReqDt.Text != "")
                {
                    if (TxtReqDt.TextLength < 10)
                    {
                        SW.IsDate(TxtReqDt.Text);
                        TxtReqDt.Clear();
                        TxtReqDt.Focus();
                    }
                    else if (TxtReqDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(TxtIssueDt.Text), Convert.ToDateTime(TxtReqDt.Text), "Issue Date") == false)
                        {
                            TxtReqDt.Text = "";
                            TxtReqDt.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtReqDt_KeyPress(object sender, KeyPressEventArgs e)
        {
           // e.Handled = true;

            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtReqDt);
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

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtIssueDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            TxtIssueDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text != "")
            {
                TxtAccYear.Text = MdlAuto.StrAccYearNew;
                _intIncNo = SW.SWGetLastRecord("Tbl_MatIssHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                TxtIssueNo.Text = "MI" + Convert.ToString(string.Format("{0:D5}", _intIncNo-1));
                string sp = TxtIssueNo.Text;
                String b,c,d,f ;
                b = TxtLocationCode.Text;
                c = TxtIssueNo.Text;
                d = "/" + TxtAccYear.Text;
                f = b.ToString() + c.ToString()+d.ToString();
                String a = SW.SWGet_Name("IssueNo", "Tbl_MatIssHd", "IssueNo", f.ToString());
                String issuedt = SW.SWGet_Name("IssueDate", "Tbl_MatIssHd", "IssueNo", a.ToString());
                if ((Convert.ToDateTime(issuedt) <= Convert.ToDateTime(TxtIssueDt.Text)))
                {
                    TxtIssueDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
                }
                
                else
                {
                    MessageBox.Show("Don't Select the Previous Issue date");
                    TxtIssueDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    return;

                }

            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtReqDt.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        public void DisplayHeaderTable(String IssueNo)
        {
            try
            {
                DataTable DT = BL.MatIssSelect("SelectHd", IssueNo, "", "", "", "", "", "", MdlAuto.SystemIP);               
                if (DT.Rows.Count>0)
                {
                    String Type = Convert.ToString(DT.Rows[0]["IssueType"]).ToString();
                    if (Type == "Shearing Request")
                    {
                        CmbIssueType.Text = "RM Conversion Request";
                    }

                    TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DT.Rows[0]["IssueDate"]) == "")
                    {
                        TxtIssueDt.Text = "";
                    }
                    else
                    {
                        TxtIssueDt.Text = Convert.ToDateTime(DT.Rows[0]["IssueDate"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(DT.Rows[0]["RequestDate"]) == "")
                    {
                        TxtReqDt.Text = "";
                    }
                    else
                    {
                        TxtReqDt.Text = Convert.ToDateTime(DT.Rows[0]["RequestDate"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(DT.Rows[0]["EndBit"]).ToString() == "1")
                    {
                        ChkEndBit.Checked = true;
                    }
                    else
                    {
                        ChkEndBit.Checked = false;
                    }


                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String IssueNo)
        {
            try
            {
                GrdMatIssue.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.MatIssSelect("SelectDt", IssueNo, "", "", "", "", "", "", MdlAuto.SystemIP);  
                int row = DT.Rows.Count;
                if (row>0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                        if (Convert.ToString(DT.Rows[i]["JobCardDate"]) == "")
                        {
                            GrdMatIssue.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GrdMatIssue.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobCardDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        GrdMatIssue.Rows[i].Cells[2].Value = DT.Rows[i]["Type"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[5].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[6].Value = DT.Rows[i]["StockQty"].ToString();
                        GrdMatIssue.Rows[i].Cells[7].Value = DT.Rows[i]["PndQty"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value = DT.Rows[i]["Quantity"].ToString();
                        GrdMatIssue.Rows[i].Cells[9].Value = DT.Rows[i]["Uom"].ToString();
                        GrdMatIssue.Rows[i].Cells[10].Value = DT.Rows[i]["MatLength"].ToString();
                        GrdMatIssue.Rows[i].Cells[11].Value = DT.Rows[i]["Width"].ToString();
                        GrdMatIssue.Rows[i].Cells[12].Value = DT.Rows[i]["Thickness"].ToString();
                        GrdMatIssue.Rows[i].Cells[13].Value = DT.Rows[i]["Density"].ToString();
                        GrdMatIssue.Rows[i].Cells[14].Value = DT.Rows[i]["SurfaceArea"].ToString();
                        GrdMatIssue.Rows[i].Cells[15].Value = DT.Rows[i]["ReqFor"].ToString();
                        GrdMatIssue.Rows[i].Cells[17].Value = DT.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerTable(String IssueNo, String Type)
        {
            try
            {
                DtData1 = BL.MatIssSelect(Type, IssueNo, "", "", "", "", "", "", MdlAuto.SystemIP);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerLOT(String IssueNo, String Type)
        {
            try
            {
                D1.Rows.Clear();
                D1 = BL.MatIssSelect(Type, IssueNo, "", "", "", "", "", "", MdlAuto.SystemIP);
       
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboPoType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmMatIssue_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdMatIssue_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (IssueType == "Shearing Request")
                {
                    if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[6].Value) == "0.00")
                    {
                        GrdMatIssue.CurrentRow.Cells[8].Value = "0.00";
                        GrdMatIssue.CurrentRow.Cells[8].ReadOnly =false;
                    }
                    else
                    {
                        GrdMatIssue.CurrentRow.Cells[8].ReadOnly = false;
                    }
                }
                if (IssueType == "Shearing Request")
                {
                    for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
                    {
                        Double IssQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[8].Value);
                        Double ReqQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[7].Value);
                        Double StkQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);

                        if (IssQty > ReqQty)
                        {
                            MessageBox.Show("Issued Quantity should not be greater than Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdMatIssue.Rows[i].Cells[8].Value = "";
                            return;
                        }
                       
                       // Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                        //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                        if (IssQty > StkQty)
                        {
                            MessageBox.Show("Available Stock Is:: " + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdMatIssue.Rows[i].Cells[8].Value = "";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }   

        private void GrdMatIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                if (IssueType == "Shearing Request")
                {
                    if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[6].Value) == "0.00")
                    {
                        GrdMatIssue.CurrentRow.Cells[8].Value = "0.00";
                        GrdMatIssue.CurrentRow.Cells[8].ReadOnly = true;
                    }
                    else
                    {
                        GrdMatIssue.CurrentRow.Cells[8].ReadOnly = false;
                    }
                }
                if (IssueType == "Shearing Request")
                {
                    for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
                    {
                        Double IssQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[8].Value);
                        Double ReqQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[7].Value);
                        Double StkQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);

                        if (IssQty > ReqQty)
                        {
                            MessageBox.Show("Issued Quantity should not be greater than Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdMatIssue.Rows[i].Cells[8].Value = "";
                            return;
                        }
                        //Double StkQty = ChkStock(Convert.ToString(GrdGenMatIss.Rows[i].Cells[2].Value));
                        //OldQty = Convert.ToDouble(SW.SWGetTblFld("IssQty", "Tbl_GenMatIssDt", "IssueNo", TxtLocationCode.Text + "" + TxtIssueNo.Text + "/" + TxtAccYear.Text, "ItemCode", MatCode, "", ""));
                        if (IssQty > StkQty)
                        {
                            MessageBox.Show("Available Stock Is:: " + StkQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                            GrdMatIssue.Rows[i].Cells[8].Value = "";
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMatIssue, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode;
                    JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                    PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                    InnerDataDelF2(DtData1, JobCardNo, PartCode);
                    SW.STRowDelete(GrdMatIssue);
                }                
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMatIssue_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillCutBitInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdMatIssue.Rows[GrdMatIssue.CurrentRow.Index].Cells[3].Value) != String.Empty)
                {

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData72")
                    {
                        GrdCutBit.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData72.Rows[inti]["ItemCode"].ToString() == TxtCutBitItemCode.Text) & (DtData72.Rows[inti]["ReqNo"].ToString() == TxtCutBitReqNo.Text))
                            {
                                GrdCutBit.Rows.Add();
                                GrdCutBit.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ItemCode"].ToString();
                                GrdCutBit.Rows[intr].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                                GrdCutBit.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdCutBit.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdCutBit.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["StockQty"].ToString();
                                GrdCutBit.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["IssueQty"].ToString();
                                intr += 1;



                            }
                        }
                        SW.SWRowHeaderNo(GrdCutBit);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdMatIssue_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.CurrentCell.ColumnIndex == 16)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        MainVisibleStatus("Disable");
                        TxtJobCardNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value));
                        TxtJobCardDate.Text = Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value);
                        TxtPartNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value));
                        TxtPartName.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[5].Value));

                        if (DtData1.Rows.Count > 0)
                        {
                            FillInnerGrid(DtData1, "DtData1");
                        }
                        else
                        {
                            if (DtDataReq.Rows.Count > 0)
                            {
                                FillReqInnerGrid(DtDataReq, "DtDataReq");
                            }
                        }

                        GrdIssueItem.Rows[0].Cells[7].Selected = true;
                        GrdIssueItem.CurrentCell = GrdIssueItem.Rows[0].Cells[7];
                    }
                    else
                    {
                        MainVisibleStatus("Disable");
                        TxtJobCardNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value));
                        TxtJobCardDate.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value));
                        TxtPartNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value));
                        TxtPartName.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[5].Value));
                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");
                        }
                        MainVisibleStatus("Disable");
                    }
                }
                if (GrdMatIssue.CurrentCell.ColumnIndex == 17)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value));
                    if (a == "Yes")
                    {
                        LotNoRequired();
                    }
                    else
                    {
                        return;
                    }
                }

                else if (GrdMatIssue.CurrentCell.ColumnIndex == 19)
                {
                    string Category = SW.SWGet_Name("Category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdMatIssue.Rows[GrdMatIssue.CurrentRow.Index].Cells[3].Value));
                    if (Category == "Cut Bit")
                    {
                        if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value) != "" && Convert.ToDouble(GrdMatIssue.CurrentRow.Cells[7].Value) > 0)
                        {
                            GrpCutBit.BringToFront();
                            GB1.Visible = false;
                            GB2.Visible = false;
                            GB3.Visible = false;
                            GrpCutBit.Visible = true;

                            TxtCutBitItemCode.Text = Convert.ToString(GrdMatIssue.Rows[GrdMatIssue.CurrentRow.Index].Cells[3].Value);
                            TxtCutBitItemName.Text = Convert.ToString(GrdMatIssue.Rows[GrdMatIssue.CurrentRow.Index].Cells[5].Value);
                            TxtCutBitReqQty.Text = Convert.ToString(GrdMatIssue.Rows[GrdMatIssue.CurrentRow.Index].Cells[6].Value);
                            TxtCutBitReqNo.Text = TxtReqNo.Text;

                            if (DtData72.Rows.Count > 0)
                            {
                                FillCutBitInnerGrid(DtData72, "DtData72");
                            }
                            else
                            {

                                DataTable dt = new DataTable();
                                dt = BL.ShearingReqSelect("SelectCutBit", TxtCutBitReqNo.Text, "", "", "", "", "");
                                if (dt.Rows.Count > 0)
                                {
                                    GrdCutBit.Rows.Clear();
                                    int i = 0;
                                    while (i < dt.Rows.Count)
                                    {
                                        GrdCutBit.Rows.Add();
                                        GrdCutBit.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                                        GrdCutBit.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                        GrdCutBit.Rows[i].Cells[2].Value = dt.Rows[i]["Length"].ToString();
                                        GrdCutBit.Rows[i].Cells[3].Value = dt.Rows[i]["Width"].ToString();
                                        GrdCutBit.Rows[i].Cells[4].Value = dt.Rows[i]["StockQty"].ToString();
                                        GrdCutBit.Rows[i].Cells[5].Value = dt.Rows[i]["ReqQty"].ToString();
                                        i += 1;
                                    }
                                    SW.SWRowHeaderNo(GrdCutBit);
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

        private void FillReqInnerGrid(DataTable DataTab1, string st)
        {
            try
            {
                if (CmbIssueType.Text != "Process Request")
                {
                    if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                    {
                        String EqualItemCode;
                        string str = null;
                        str = DataTab1.ToString();
                        if (st == "DtDataReq")
                        {
                            GrdIssueItem.Rows.Clear();
                            int inti = 0;
                            int intj = 0;
                            intj = DataTab1.Rows.Count;
                            int intr = 0;
                            intr = 0;
                            for (inti = 0; inti <= intj - 1; inti++)
                            {
                                string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                                //if ((DtDataReq.Rows[inti]["ReqNo"].ToString() == TxtReqNo.Text) & (DtDataReq.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) & (DtDataReq.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                                //{
                                    GrdIssueItem.Rows.Add();
                                    GrdIssueItem.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["GroupCode"].ToString();
                                    GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                    GrdIssueItem.Rows[intr].Cells[2].Value = DataTab1.Rows[inti]["InnerItemCode"].ToString();
                                    GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    GrdIssueItem.Rows[intr].Cells[4].Value = DataTab1.Rows[inti]["InnerItemName"].ToString();
                                    //GrdIssueItem.Rows[intr].Cells[6].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                    decimal reqQty = Convert.ToDecimal(DataTab1.Rows[inti]["ReqQty"]);
                                    int ceilQty = (int)Math.Ceiling(reqQty);
                                    GrdIssueItem.Rows[intr].Cells[6].Value = ceilQty;
                                    GrdIssueItem.Rows[intr].Cells[11].Value = DataTab1.Rows[inti]["UOM"].ToString();
                                    String JobCardNo, CustCode, JobCardType;
                                    JobCardNo = DtDataReq.Rows[inti]["JobCardNo"].ToString();
                                    
                                    CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                                    JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                                    string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    if (MaterialType == "")
                                    {
                                        EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo);
                                        if (EqualItemCode != "")
                                        {
                                            MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "EqualItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                        }
                                            //new TS
                                        else
                                        {
                                            MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "FGcode", DataTab1.Rows[inti]["InnerItemCode"].ToString());

                                        }
                                        //end
                                    }

                                    if (JobCardType == "Manufacturing")
                                    {
                                        //newly added hemadevi a
                                        FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                                        string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                                        MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);

                                        DataTable Tool = new DataTable();
                                        Tool = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                                        if (Tool.Rows.Count > 0)
                                        {
                                            if (IssueSc == "Yes")
                                            {
                                                GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                            }
                                            else
                                            {
                                                if (DataTab1.Rows[inti]["ChkIsssue"].ToString() == "1")
                                                {
                                                    GrdIssueItem.Rows[intr].Cells[8].Value = SW.SWGet_SumQtyTwo("Qty", "ViwIssueStkVsPnd", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                                    GrdIssueItem.Rows[intr].Cells[10].ReadOnly = false;
                                                }
                                                else
                                                {

                                                    GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                                    GrdIssueItem.Rows[intr].Cells[8].Value = "0.000000";
                                                    GrdIssueItem.Rows[intr].Cells[10].ReadOnly = true;
                                                }
                                            }
                                        }
                                        //newly added hemadevi a

                                        else
                                        {
                                            if (DataTab1.Rows[inti]["ChkIsssue"].ToString() == "1")
                                            {
                                                GrdIssueItem.Rows[intr].Cells[8].Value = SW.SWGet_SumQtyTwo("Qty", "ViwIssueStkVsPnd", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                                GrdIssueItem.Rows[intr].Cells[10].ReadOnly = false;
                                            }
                                            else
                                            {

                                                GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "PartItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                                GrdIssueItem.Rows[intr].Cells[8].Value = "0.000000";
                                                GrdIssueItem.Rows[intr].Cells[10].ReadOnly = true;
                                            }
                                            
                                        }
                                    }
                                    else
                                    {
                                        GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyThree("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "CustCode", CustCode, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    }
                                    
                                    if (SubAssmlyIssue == "Yes")
                                    {
                                        DataTable DtStk = new DataTable();
                                        Double StkQty = 0;
                                        DtStk = BL.MatReqselect("MainStockIssue", JobCardType, TxtLocationCode.Text, CustCode, DataTab1.Rows[inti]["InnerItemCode"].ToString(), MaterialType, "", "");
                                        if (DtStk.Rows.Count > 0)
                                        {
                                            if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                                            {
                                                StkQty = 0;
                                            }
                                            else
                                            {
                                                StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                                            }
                                        }
                                        GrdIssueItem.Rows[intr].Cells[7].Value = StkQty.ToString();
                                    }
                                    
                                 //   GrdIssueItem.Rows[intr].Cells[9].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                    decimal reqQty1 = Convert.ToDecimal(DataTab1.Rows[inti]["ReqQty"]);
                                    int ceilQty1 = (int)Math.Ceiling(reqQty1);
                                    GrdIssueItem.Rows[intr].Cells[9].Value = ceilQty1;
                                    //GrdIssueItem.Rows[intr].Cells[7].Value = "0.0";
                                    if (Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[6].Value) > Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value))
                                    {
                                        GrdIssueItem.Rows[intr].Cells[9].Value = Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value);
                                    }
                                    GrdIssueItem.Rows[intr].Cells[9].ReadOnly = false;

                                    intr += 1;
                                //}
                            }
                        }
                    }
                }
                else
                {
                    //if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                    //{
                    String EqualItemCode;
                    string str = null;
                    str = DataTab1.ToString();
                    if (st == "DtDataReq")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab1.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                            if ((DtDataReq.Rows[inti]["ReqNo"].ToString() == TxtReqNo.Text) & (DtDataReq.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) & (DtDataReq.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["GroupCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab1.Rows[inti]["InnerItemCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab1.Rows[inti]["InnerItemName"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[6].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                decimal reqQty = Convert.ToDecimal(DataTab1.Rows[inti]["ReqQty"]);
                                int ceilQty = (int)Math.Ceiling(reqQty);
                                GrdIssueItem.Rows[intr].Cells[6].Value = ceilQty;
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab1.Rows[inti]["UOM"].ToString();
                                String JobCardNo, CustCode, JobCardType;
                                JobCardNo = DtDataReq.Rows[inti]["JobCardNo"].ToString();
                                CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                                JobCardType = SW.SWGet_Name("category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[intr].Cells[2].Value));
                                string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                if (MaterialType == "")
                                {
                                    EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo);
                                    if (EqualItemCode != "")
                                    {
                                        MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "EqualItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    }
                                }
                                if (JobCardType == "Raw Material")
                                {
                                    GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                }
                                else if (JobCardType == "Sub Assembly")
                                {
                                    GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_PartStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                }
                                // GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyThree("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "CustCode", CustCode, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());

                                //GrdIssueItem.Rows[intr].Cells[8].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                decimal reqQty1 = Convert.ToDecimal(DataTab1.Rows[inti]["ReqQty"]);
                                int ceilQty1 = (int)Math.Ceiling(reqQty1);
                                GrdIssueItem.Rows[intr].Cells[8].Value = ceilQty1;
                                //GrdIssueItem.Rows[intr].Cells[7].Value = "0.0";
                                if (Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[5].Value) > Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value))
                                {
                                    GrdIssueItem.Rows[intr].Cells[8].Value = Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value);
                                }
                                GrdIssueItem.Rows[intr].Cells[8].ReadOnly = false;

                                intr += 1;
                            }
                        }
                    }
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillReqInnerGridNew(DataTable DataTab1, string st)
        {
            try
            {
                if (GrdMatIssue.CurrentRow.Cells[3].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab1.ToString();
                    if (st == "DtDataReq")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab1.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtDataReq.Rows[inti]["ReqNo"].ToString() == TxtReqNo.Text) & (DtDataReq.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["GroupCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab1.Rows[inti]["InnerItemCode"].ToString();

                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab1.Rows[inti]["InnerItemName"].ToString();
                            
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab1.Rows[inti]["InnerItemName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab1.Rows[inti]["UOM"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());


                                if (DataTab1.Rows[inti]["ChkIsssue"].ToString() == "1")
                                {
                                    GrdIssueItem.Rows[intr].Cells[8].Value = SW.SWGet_SumQtyTwo("Qty", "ViwIssueStkVsPnd", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    GrdIssueItem.Rows[intr].Cells[10].ReadOnly = false;
                                }
                                else
                                {

                                    GrdIssueItem.Rows[intr].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                    GrdIssueItem.Rows[intr].Cells[8].Value = "0.000000";
                                    GrdIssueItem.Rows[intr].Cells[10].ReadOnly = true;
                                }
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[7].Value = "0.0";
                                if (Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[6].Value) > Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value))
                                {
                                    GrdIssueItem.Rows[intr].Cells[9].Value = Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[7].Value);
                                }
                                GrdIssueItem.Rows[intr].Cells[9].ReadOnly = false;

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

        private void InnerReqDataDel(DataTable DT2)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtReqNo.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        String ItemCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);

                        if ((DtDataReq.Rows[j - 1][0].ToString() == ReqNo & DtDataReq.Rows[j - 1][1].ToString() == JobCardNo) & DtDataReq.Rows[j - 1][2].ToString() == ItemCode)
                        {
                            DtDataReq.Rows.Remove(DtDataReq.Rows[j - 1]);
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
        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                GB1.Visible = false;
                GB2.Visible = false;
                GB3.Visible = false;
                GB4.Visible = true;
                Visiblefalse();
            }
            else
            {
                GB4.Visible = false;
                GB1.Visible = true;
                GB2.Visible = true;
                GB3.Visible = true;                
                Visibletrue();
            }
        }

        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }
            LblHelp.Visible = false;
            LblDate.Visible = false;
            LblDelRow.Visible = false;
        }
        
        private void Visiblefalse()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = false;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = false;
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["IssueNo"].ToString() == TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["IssueType"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["StockQuantity"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["BulkStock"].ToString();
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["IssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["BulkIssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Uom"].ToString();

                                GrdIssueItem.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["ExpQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[14].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                GrdIssueItem.Rows[intr].Cells[15].Value = DataTab.Rows[inti]["EndBit"].ToString();
                                GrdIssueItem.Rows[intr].Cells[16].Value = DataTab.Rows[inti]["Remarks"].ToString();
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

        private void FillInnerGridNew(DataTable DataTab, string st)
        {
            try
            {
                if (GrdMatIssue.CurrentRow.Cells[3].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["IssueNo"].ToString() == TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["IssueType"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["StockQuantity"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["BulkStock"].ToString();
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["IssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["BulkIssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GrdIssueItem.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["ExpQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[14].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                GrdIssueItem.Rows[intr].Cells[15].Value = DataTab.Rows[inti]["EndBit"].ToString();
                                GrdIssueItem.Rows[intr].Cells[16].Value = DataTab.Rows[inti]["Remarks"].ToString();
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
                String IssueNo = Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        String PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);

                        if ((DtData1.Rows[j - 1][0].ToString() == IssueNo & DtData1.Rows[j - 1][1].ToString() == JobCardNo) & DtData1.Rows[j - 1][2].ToString() == PartCode)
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

        private void InnerDataDelNew(DataTable DT1)
        {
            try
            {
                String IssueNo = Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //String JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        String PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);

                        if (DtData1.Rows[j - 1][0].ToString() == IssueNo & DtData1.Rows[j - 1][2].ToString() == PartCode)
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

        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntIssueNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntIssueNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)))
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                int Count1=0;
                for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                {
                   Double ss = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value);
                   if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value) != 0 || Convert.ToDouble(GrdIssueItem.Rows[i].Cells[10].Value) != 0)
                    {
                        Count1 = Count1 + 1;
                    }
                }
                if (Count1 == 0)
                {
                    MessageBox.Show("Enter the Issue Quanlity");
                    return;
                }
                
                if (SW.SWGridValidate(GrdIssueItem))
                {                                                         
                    int count = GrdIssueItem.RowCount;
                    InnerDataDel(DtData1);
                    CheckStockQty();
                    for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                    {

                        if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value) > 0 || Convert.ToDouble(GrdIssueItem.Rows[i].Cells[10].Value) > 0)
                        {
                            String com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
                            DRow1 = DtData1.NewRow();
                            DRow1["IssueNo"] = Convert.ToString(com);
                            //DRow1["MaterialCode"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                            //String JobCardNo = SW.SWGet_NameTwo("JobCardNo", "Tbl_MatReqInn", "ReqNo", TxtReqNo.Text, "InnerItemCode", MatCode);
                            //if (JobCardNo == "")
                            //{
                            //    JobCardNo = SW.SWGet_NameTwo("JobCardNo", "Tbl_MatReqInn", "ReqNo", TxtReqNo.Text, "ItemCode", MatCode);
                            //}
                            //DRow1["JobCardNo"] = JobCardNo;
                            DRow1["JobCardNo"] = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                            DRow1["ItemCode"] = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                            DRow1["GroupCode"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                            DRow1["GroupName"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[1].Value);
                            DRow1["MaterialCode"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                            DRow1["MaterialName"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[4].Value);
                            DRow1["IssueType"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[5].Value);
                            DRow1["ReqQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[6].Value);

                            if (GrdIssueItem.Rows[i].Cells[7].Value == null)
                            {
                                DRow1["StockQuantity"] = 0.00;
                            }
                            else
                            {
                                DRow1["StockQuantity"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[7].Value);
                            }


                            if (GrdIssueItem.Rows[i].Cells[8].Value == null)
                            {
                                DRow1["BulkStock"] = 0.00;
                            }
                            else
                            {
                                DRow1["BulkStock"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[8].Value);
                            }
                            if (GrdIssueItem.Rows[i].Cells[9].Value == null)
                            {
                                DRow1["IssueQty"] = 0.00;
                            }
                            else
                            {
                                DRow1["IssueQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[9].Value);
                            }
                            if (GrdIssueItem.Rows[i].Cells[10].Value == null)
                            {
                                DRow1["BulkIssueQty"] = 0.00;
                            }
                            else
                            {
                                DRow1["BulkIssueQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[10].Value);
                            }
                            DRow1["Uom"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[11].Value);
                            if (GrdIssueItem.Rows[i].Cells[13].Value == null)
                            {
                                DRow1["ExpQty"] = 0.00;
                            }
                            else
                            {
                                DRow1["ExpQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[13].Value);
                            }
                            if (GrdIssueItem.Rows[i].Cells[14].Value == null)
                            {
                                DRow1["Scrap"] = 0.00;
                            }
                            else
                            {
                                DRow1["Scrap"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[14].Value);
                            }
                            if (GrdIssueItem.Rows[i].Cells[15].Value == null)
                            {
                                DRow1["EndBit"] = 0.00;
                            }
                            else
                            {
                                DRow1["EndBit"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[15].Value);
                            }
                            DRow1["Remarks"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[16].Value);
                            DRow1["SINO"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = GrdMatIssue.CurrentCell.RowIndex + 1;
                            DRow1["SystemIP"] = MdlAuto.SystemIP;
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }
                    }
                    if (CmbIssueType.Text != "Process Request")
                    {
                        if (ChkInnerStockQty() == false)
                        {
                            return;
                        }
                        if (ChkInnerQtyLOt() == false)
                        {
                            return;
                        }
                    }
                    //ChkInnerQtylotno();
                    MainVisibleStatus("Enable");
                    LblHelp.Visible = false;
                    LblDate.Visible = false;
                    LblDelRow.Visible = false;
                  
                    foreach (DataGridViewRow dgvrow in GrdMatIssue.Rows)
                    {
                       GrdMatIssue.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                    }                   
                //Skip:
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerQtyLOt()
        {

            bool LotValue = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                //DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //           DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                           for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                           {
                               string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));
                               if (a == "Yes")
                               {
                                   if (ChkInnerQtyLinq(Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value), Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value), LotValue) == false)
                                   {
                                       return false;
                                   }
                               }
                           }
                //DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return LotValue;
        }
        private bool ChkInnerQtyLinq(string Itemcode, double LotQty, bool LotValue)
        {
            var Results = from row in DtDatalot.AsEnumerable()
                          where ((row.Field<string>("PartCode") == Itemcode))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                double sumObject;
                sumObject = Convert.ToDouble(Found.Compute("Sum(ReceivedQty)", "PartCode = '" + Itemcode + "'"));

                if (LotQty != sumObject)
                {
                    MessageBox.Show("Lot Qty is Mismatched in Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LotValue = false;
                    return false;
                }

            }
            else
            {
                MessageBox.Show("Lot is Missing For This Item Row :" + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                LotValue = false;
                return false;
            }

            return LotValue;

        }


        private void ChkInnerQtylotno()
        {

            try
            {
                for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));

                    String Itemcode = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                    if (a == "Yes")
                    {
                        MessageBox.Show(" Please Check Lot No For this Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        LotNoRequired();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
           
        }

        private void BtnInnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
                LblDate.Visible = false;
                LblDelRow.Visible = false;
                GrdIssueItem.Rows.Clear();
                MainVisibleStatus("Enable");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIssueItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
                }
                if (GrdIssueItem.CurrentCell.ColumnIndex == 9 ||  GrdIssueItem.CurrentCell.ColumnIndex == 10 ||GrdIssueItem.CurrentCell.ColumnIndex == 11 || GrdIssueItem.CurrentCell.ColumnIndex == 12)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[9].Value)) || !string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[10].Value)))
                       {
                           if (Convert.ToDouble(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[9].Value) + Convert.ToDouble(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[10].Value) > 0)
                            {
                                if (MdlAuto.CompanyName != "Kusakabe India Private Limited")
                                {
                                    CheckStockQtyItemWise(GrdIssueItem.CurrentRow.Index);
                                }
                            }
                       }
                    }
                }
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                {
                    GrdIssueItem.CurrentRow.Cells[9].ReadOnly = false;
                    GrdIssueItem.CurrentRow.Cells[15].ReadOnly = false;
                }
                else
                {
                    GrdIssueItem.CurrentRow.Cells[9].ReadOnly = true;
                    GrdIssueItem.CurrentRow.Cells[15].ReadOnly = true;
                }

                if (IssueType == "Shearing Request")
                {
                    GrdIssueItem.CurrentRow.Cells[9].ReadOnly = false;
                }
                else
                {
                    GrdIssueItem.CurrentRow.Cells[9].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIssueItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
                }

                if (GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 9 || GrdIssueItem.CurrentCell.ColumnIndex == 11)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                    {
                     //   CheckStockQty();
                      
                        //  Calculation();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F2;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
                    
                    //if (GrdIssueItem.CurrentCell.ColumnIndex==7)
                    //{
                    //    GrdIssueItem.CurrentCell = GrdIssueItem[7, GrdIssueItem.CurrentRow.Index + 1];
                    //}
                    //else
                    //{
                    //    SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
                    //}
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.Rows.Count > 0)
                    {
                        String JobCardNo, PartCode;
                        JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                        SW.STRowDelete(GrdIssueItem);
                        InnerDataDelF2(DtData1, JobCardNo, PartCode);
                    }
                }
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void CheckShearingStockQty()
        {
            String ItemCode;
            Double StockQty, IssueQty;
            StockQty = 0; IssueQty = 0;
            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                ItemCode = Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value);
                StockQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);
                IssueQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[8].Value);

                if (IssueQty > StockQty)
                {
                    MessageBox.Show("Available Stock in Row No: " + (i + 1) + " is " + StockQty, SW.strCompanyName);
                    //GrdMatIssue.Rows[i].Cells[6].Value = "0.00";
                }
            }
        }

        private void CheckStockQty()
        {
            if (CmbIssueType.Text != "Process Request")
            {
                if (ChkStFlag == true)
                {
                    String JobCardNo, PartCode, GroupCode, MatCode, CustCode, JobCardType;
                    String EqualItemCode;
                    Double StkQty, IssueQty, ReqQty, OldQty, BulkQty = 0, BulkStk = 0, BulkStkOld = 0;
                    StkQty = 0; IssueQty = 0; ReqQty = 0; OldQty = 0;

                    for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                    {
                        string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                        MatCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                        JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        //JobCardNo = SW.SWGet_NameTwo("JobCardNo", "Tbl_MatReqInn", "ReqNo", TxtReqNo.Text, "InnerItemCode", MatCode);
                        //if (JobCardNo == "")
                        //{
                        //    JobCardNo = SW.SWGet_NameTwo("JobCardNo", "Tbl_MatReqInn", "ReqNo", TxtReqNo.Text, "ItemCode", MatCode);
                        //}
                        CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                        JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                        PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                        GroupCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                       
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value);
                        BulkQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[10].Value);
                        ReqQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[6].Value);
                        string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", MatCode);
                        if (MaterialType == "")
                        {
                            EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo",  JobCardNo);
                            if (EqualItemCode != "")
                            {
                                MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "EqualItemCode", MatCode);
                            }
                        }
                        if (IssueQty > 0)
                        {
                            DataTable DTStk = new DataTable();
                            DataTable DtStkOld = new DataTable();

                            if (JobCardType == "Manufacturing")
                            {
                                // Newly Added HEMADEVI 
                                FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                                string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                                MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                                DataTable Tool = new DataTable();
                                Tool = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                                if (Tool.Rows.Count > 0)
                                {
                                    if (IssueSc == "Yes")
                                    {
                                        if (FlwproItemCheck == "Subcontractor")
                                        {
                                            DTStk = BL.MatIssStockSelect("PartStockProject", "", TxtLocationCode.Text, "", "", MatCode);
                                        }
                                        else
                                        {
                                            DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                        }
                                    }
                                    else
                                    {
                                        DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                    }
                                }
                                // Newly Added HEMADEVI 
                                else
                                {
                                    DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                }
                            }
                            else
                            {
                                DTStk = BL.MatIssStockSelect("CustItemStock", "", TxtLocationCode.Text, CustCode, "", MatCode);
                            }
                            if (SubAssmlyIssue == "Yes")
                            {
                                if (JobCardType == "Manufacturing")
                                {
                                    DTStk = BL.MatIssStockSelect("ItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                                }
                                else
                                {
                                    DTStk = BL.MatIssStockSelect("CustItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                                }

                            }

                            if (DTStk.Rows.Count > 0)
                            {
                                if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                                {
                                    StkQty = 0;
                                }
                                else
                                {
                                    StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"]);
                                }
                            }
                            // newly added hemadevi
                            String IssueSc1 = "";
                            FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                            IssueSc1 = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                            MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                            DtInn = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                            if (DtInn.Rows.Count > 0)
                            {
                                if (IssueSc1 == "Yes")
                                {
                                    if (FlwproItemCheck == "Subcontractor")
                                    {
                                        DtStkOld = BL.MatIssStockSelect("PartStockProjectOld", "", TxtLocationCode.Text, "", "", MatCode);
                                        //DtStkOld = BL.MatIssStockSelect("PartStockProjectOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                    }
                                    else
                                    {
                                        DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                    }
                                }
                                else
                                {
                                    DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                }
                            }
                            else
                            {
                                DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                            }
                            if (SubAssmlyIssue == "Yes")
                            {
                                DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);
                            }

                            // newly added hemadevi
                            if (DtStkOld.Rows.Count > 0)
                            {
                                if (DtStkOld.Rows[0]["OldQty"] == DBNull.Value)
                                {
                                    OldQty = 0;
                                }
                                else
                                {
                                    OldQty = Convert.ToDouble(DtStkOld.Rows[0]["OldQty"]);
                                }
                            }

                            if (ReqQty < IssueQty)
                            {
                                string Flag = SW.SWGet_Name("ChkIsssue", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));
                                if (Flag == "0")
                                {
                                    MessageBox.Show("Issue Quantity should not be greater then Req. Quantity in Row No:" + (i + 1), SW.strCompanyName);
                                    GrdIssueItem.Rows[i].Cells[9].Value = "0.00";
                                    GrdIssueItem.Rows[i].Cells[9].Value = "";
                                    return;
                                }
                            }
                            else if (IssueQty > (StkQty + OldQty))
                            {
                                MessageBox.Show("Available Stock in Row No:" + (i + 1) + " is " + StkQty, SW.strCompanyName);
                                GrdIssueItem.Rows[i].Cells[9].Value = "0.00";
                                return;
                            }
                            
                            string Flagisuue = SW.SWGet_Name("ChkIsssue", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));




                            if (Flagisuue == "1")
                            {

                                if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[6].Value) < BulkQty)
                                {
                                    MessageBox.Show("Bulk Issue Quantity should not be greater then Req. Quantity in Row No:" + (i + 1), SW.strCompanyName);
                                    GrdIssueItem.Rows[i].Cells[10].Value = "0.00";
                                   // CheckStockQty = false;
                                    break;
                                }

                                if (IssueQty > 0 && BulkQty > 0)
                                {
                                    MessageBox.Show("Select Any One General Stock Or BulkIssue Stock  Row No:" + (i + 1), SW.strCompanyName);
                                    GrdIssueItem.Rows[i].Cells[10].Value = "0.00";
                                    //CheckStockQty = false;
                                    break;
                                }

                                BulkQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[10].Value);
                                DTStk = BL.MatIssStockSelect("BulkStock", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                if (DTStk.Rows.Count > 0)
                                {
                                    if (DTStk.Rows[0]["BulkStk"] == DBNull.Value)
                                    {
                                        BulkStk = 0;
                                    }
                                    else
                                    {
                                        BulkStk = Convert.ToDouble(DTStk.Rows[0]["BulkStk"]);
                                    }

                                    if (DTStk.Rows[0]["BulkOldQty"] == DBNull.Value)
                                    {
                                        BulkStkOld = 0;
                                    }
                                    else
                                    {
                                        BulkStkOld = Convert.ToDouble(DTStk.Rows[0]["BulkOldQty"]);
                                    }
                                }

                                if (BulkQty > (BulkStk + BulkStkOld))
                                {
                                    MessageBox.Show("Available BulkStock in Row No:" + (i + 1) + " is " + Convert.ToDouble(BulkStk + BulkStkOld), SW.strCompanyName);
                                    GrdIssueItem.Rows[i].Cells[10].Value = "0.00";
                                    //CheckStockQty = false;
                                    break;
                                }

                            }

                        }
                    }
                }
            }
            else
            {
                if (ChkStFlag == true)
                {
                    String JobCardNo, PartCode, GroupCode, MatCode, CustCode, JobCardType;
                    String EqualItemCode;
                    Double StkQty, IssueQty, ReqQty, OldQty;
                    StkQty = 0; IssueQty = 0; ReqQty = 0; OldQty = 0;

                    for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                    {
                        string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                        JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                        CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                        JobCardType = SW.SWGet_Name("category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));
                        //JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                        PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                        GroupCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                        MatCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value);
                        ReqQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[6].Value);
                        string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", MatCode);
                        if (MaterialType == "")
                        {
                            EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo);
                            if (EqualItemCode != "")
                            {
                                MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo",  JobCardNo, "EqualItemCode", MatCode);
                            }
                        }
                        if (IssueQty > 0)
                        {
                            DataTable DTStk = new DataTable();
                            DataTable DtStkOld = new DataTable();

                            //if (JobCardType == "Manufacturing")
                            //{
                                // Newly Added HEMADEVI 
                                FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                                string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                                MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                                DataTable Tool = new DataTable();
                                Tool = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                                //if (Tool.Rows.Count > 0)
                                //{
                                    //if (IssueSc == "Yes")
                                    //{
                                if (JobCardType == "Sub Assembly")
                                        {
                                            DTStk = BL.MatIssStockSelect("PartStockProject", "", TxtLocationCode.Text, "", "", MatCode);
                                        }
                                else if (JobCardType == "Raw Material")
                                        {
                                            DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                        }
                                    //}
                                    //else
                                    //{
                                    //    DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                    //}
                               // }
                                // Newly Added HEMADEVI 
                                //else
                                //{
                                //    DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                                //}
                            //}
                            //else
                            //{
                            //    DTStk = BL.MatIssStockSelect("CustItemStock", "", TxtLocationCode.Text, CustCode, "", MatCode);
                            //}
                            //if (SubAssmlyIssue == "Yes")
                            //{
                            //    if (JobCardType == "Manufacturing")
                            //    {
                            //        DTStk = BL.MatIssStockSelect("ItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                            //    }
                            //    else
                            //    {
                            //        DTStk = BL.MatIssStockSelect("CustItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                            //    }

                            //}

                            if (DTStk.Rows.Count > 0)
                            {
                                if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                                {
                                    StkQty = 0;
                                }
                                else
                                {
                                    StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"]);
                                }
                            }
                            // newly added hemadevi
                            String IssueSc1 = "";
                            FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
                            IssueSc1 = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
                            MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                            DtInn = BL.MatReqselect("ToolMainPartSCDC", "", MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                            if (DtInn.Rows.Count > 0)
                            {
                                if (IssueSc1 == "Yes")
                                {
                                    if (FlwproItemCheck == "Subcontractor")
                                    {
                                        DtStkOld = BL.MatIssStockSelect("PartStockProjectOld", "", TxtLocationCode.Text, "", "", MatCode);
                                        //DtStkOld = BL.MatIssStockSelect("PartStockProjectOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                    }
                                    else
                                    {
                                        DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                    }
                                }
                                else
                                {
                                    DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                                }
                            }
                            else
                            {
                                DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);

                            }
                            if (SubAssmlyIssue == "Yes")
                            {
                                DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);
                            }

                            // newly added hemadevi
                            if (DtStkOld.Rows.Count > 0)
                            {
                                if (DtStkOld.Rows[0]["OldQty"] == DBNull.Value)
                                {
                                    OldQty = 0;
                                }
                                else
                                {
                                    OldQty = Convert.ToDouble(DtStkOld.Rows[0]["OldQty"]);
                                }
                            }

                            if (ReqQty < IssueQty)
                            {
                                string Flag = SW.SWGet_Name("ChkIsssue", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value));
                                if (Flag == "0")
                                {
                                    MessageBox.Show("Issue Quantity should not be greater then Req. Quantity in Row No:" + (i + 1), SW.strCompanyName);
                                    GrdIssueItem.Rows[i].Cells[9].Value = "0.00";
                                    GrdIssueItem.Rows[i].Cells[9].Value = "";
                                    return;
                                }
                            }
                            else if (IssueQty > (StkQty + OldQty))
                            {
                                MessageBox.Show("Available Stock in Row No:" + (i + 1) + " is " + StkQty, SW.strCompanyName);
                                GrdIssueItem.Rows[i].Cells[9].Value = "0.00";
                                return;
                            }
                        }
                    }
                }
            }
        }

        private void CheckStockQtyItemWise(int Rowno)
        {
            String JobCardNo, PartCode, GroupCode, MatCode, CustCode, JobCardType;
            String EqualItemCode;
            Double StkQty, IssueQty, ReqQty, OldQty, BulkStk = 0, BulkStkOld = 0;
            StkQty = 0; IssueQty = 0; ReqQty = 0; OldQty = 0;
            string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
            JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
            CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
            JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
            PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
            GroupCode = Convert.ToString(GrdIssueItem.Rows[Rowno].Cells[0].Value);
            MatCode = Convert.ToString(GrdIssueItem.Rows[Rowno].Cells[2].Value);
            IssueQty = Convert.ToDouble(GrdIssueItem.Rows[Rowno].Cells[9].Value);
            ReqQty = Convert.ToDouble(GrdIssueItem.Rows[Rowno].Cells[6].Value);
            string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo, "ItemCode", MatCode);

            if (MaterialType == "")
            {
                EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", JobCardNo);
                if (EqualItemCode != "")
                {
                    MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo",  JobCardNo, "EqualItemCode", MatCode);
                }
            }

            if (IssueQty > 0)
            {
                DataTable DTStk = new DataTable();
                DataTable DtStkOld = new DataTable();

                if (JobCardType == "Manufacturing")
                {
                    DTStk = BL.MatIssStockSelect("ItemStock", "", TxtLocationCode.Text, "", "", MatCode);
                }
                else
                {
                    DTStk = BL.MatIssStockSelect("CustItemStock", "", TxtLocationCode.Text, CustCode, "", MatCode);
                }
                if (SubAssmlyIssue == "Yes")
                {
                    if (JobCardType == "Manufacturing")
                    {
                        DTStk = BL.MatIssStockSelect("ItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                    }
                    else
                    {
                        DTStk = BL.MatIssStockSelect("CustItemStockAssm", "", TxtLocationCode.Text, CustCode, MaterialType, MatCode);
                    }

                }
                if (DTStk.Rows.Count > 0)
                {
                    if (DTStk.Rows[0]["Qty"] == DBNull.Value)
                    {
                        StkQty = 0;
                    }
                    else
                    {
                        StkQty = Convert.ToDouble(DTStk.Rows[0]["Qty"]);
                    }
                }

                DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);
                if (SubAssmlyIssue == "Yes")
                {
                    DtStkOld = BL.MatIssStockSelect("ItemStockOld", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);
                }
                if (DtStkOld.Rows.Count > 0)
                {
                    if (DtStkOld.Rows[0]["OldQty"] == DBNull.Value)
                    {
                        OldQty = 0;
                    }
                    else
                    {
                        OldQty = Convert.ToDouble(DtStkOld.Rows[0]["OldQty"]);
                    }
                }
               Double BulkQty = 0;
                string BulkIssue = SW.SWGet_Name("ChkIsssue", "Tbl_ItemHd", "ItemCode", MatCode);
                if (BulkIssue == "1")
                {
                    BulkQty = Convert.ToDouble(GrdIssueItem.Rows[Rowno].Cells[10].Value);
                    DTStk = BL.MatIssStockSelect("BulkStock", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, JobCardNo, PartCode, MatCode);
                    if (DTStk.Rows.Count > 0)
                    {
                        if (DTStk.Rows[0]["BulkStk"] == DBNull.Value)
                        {
                            BulkStk = 0;
                        }
                        else
                        {
                            BulkStk = Convert.ToDouble(DTStk.Rows[0]["BulkStk"]);
                        }

                        if (DTStk.Rows[0]["BulkOldQty"] == DBNull.Value)
                        {
                            BulkStkOld = 0;
                        }
                        else
                        {
                            BulkStkOld = Convert.ToDouble(DTStk.Rows[0]["BulkOldQty"]);
                        }
                    }

                    if (BulkQty > (BulkStk + BulkStkOld))
                    {
                        MessageBox.Show("Available BulkStock in Row No:" + (Rowno + 1) + " is " + Convert.ToDouble(BulkStk + BulkStkOld), SW.strCompanyName);
                        GrdIssueItem.Rows[Rowno].Cells[10].Value = "0.00";
                        return;
                    }

                }


                //if (ReqQty < IssueQty)
                //{
                //    string BulkIssue = SW.SWGet_Name("ChkIsssue", "Tbl_ItemHd", "ItemCode", MatCode);
                //    if (BulkIssue != "1")
                //    {
                //        MessageBox.Show("Issue Quantity should not be greater then Req. Quantity in Row No:" + (Rowno + 1), SW.strCompanyName);
                //        GrdIssueItem.Rows[Rowno].Cells[7].Value = "0.00";
                //        GrdIssueItem.Rows[Rowno].Cells[7].Value = "";
                //        return;
                //    }
                //}
                if (IssueQty > (StkQty + OldQty))
                {
                    MessageBox.Show("Available Stock in Row No:" + (Rowno + 1) + " is " + StkQty, SW.strCompanyName);
                    GrdIssueItem.Rows[Rowno].Cells[8].Value = "0.00";
                    return;
                }
            }
        }

        private void Calculation()
        {
            String PartNo,GroupCode,MatCode;
            Double Scrap = 0.00, ExpQty = 0.00, IssueQty = 0.00, Norms = 0.00, FGWeight = 0.00;
            for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
            {
                if (ChkStFlag == true)
                {
                    PartNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                    GroupCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                    MatCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                    string sp = PartNo;
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());
                    Norms = Convert.ToDouble(SW.SWGet_NameTwo("Norms", "Tbl_BOMDt", "ItemCode", PartNo,"GrdItemCode", MatCode));
                    FGWeight = Convert.ToDouble(SW.SWGet_NameTwo("FcWeight", "Tbl_BOMDt", "ItemCode", PartNo,"GrdItemCode", MatCode));
                    if (Norms == 0) Norms = 1;
                    if (Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value) == "RM")
                    {
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value);
                        ExpQty = IssueQty / Norms;
                        GrdIssueItem.Rows[i].Cells[13].Value = ExpQty;
                        GrdIssueItem.Rows[i].Cells[13].Value = Math.Round(ExpQty, 0).ToString();
                        Scrap = IssueQty - (ExpQty * FGWeight);
                        GrdIssueItem.Rows[i].Cells[14].Value = Scrap.ToString();
                    }
                    else
                    {
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[9].Value);
                        ExpQty = IssueQty / Norms;
                        GrdIssueItem.Rows[i].Cells[13].Value = ExpQty;                       
                        Scrap = 0;
                        GrdIssueItem.Rows[i].Cells[14].Value = Scrap.ToString();
                    }
                }
            }
        }

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReqDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Requisition Date", Convert.ToDateTime(TxtIssueDt.Text), Convert.ToDateTime(TxtReqDt.Text), "Issue Date") == false)
                    {
                        TxtReqDt.Text = "";
                        TxtReqDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatIssue_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Material Issue");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (IssueType == "Shearing Request")
                {
                    GrdMatIssue.Tag = "OOOSOSOONSOOOOOOOOOO";
                }
                else
                {
                    GrdMatIssue.Tag = "OOOSOSOONSOOOOOOOOOO";
                }

                if (IssueType == "Shearing Request")
                {
                    int count = 0;
                    for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
                    {
                        if (Convert.ToDouble(GrdMatIssue.Rows[i].Cells[8].Value) != 0.00)
                        {
                            count = count + 1;
                        }
                    }
                    if (count == 0)
                    {
                        MessageBox.Show("Enter the IssueQty", SW.strCompanyName);
                        return;
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    
                    if (SW.ChkRepeatData("Tbl_MatIssHd", "IssueNo", TxtLocationCode.Text + TxtIssueNo.Text+"/"+ TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }

                    DataTable DTPrd = new DataTable();
                    DataTable DtDC = new DataTable();

                    DTPrd = BL.MatIssSelect("ProdOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                    DtDC = BL.MatIssSelect("SCDCOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);

                    if (DTPrd.Rows.Count > 0 || DtDC.Rows.Count > 0)
                    {
                        int VarPrd = Convert.ToInt16(DTPrd.Rows[0]["IncNo"]);
                        int VarDC = Convert.ToInt16(DtDC.Rows[0]["IncNo"]);

                        if (VarPrd > 0 || VarDC > 0)
                        {
                            MessageBox.Show("This Issue No Move To Another Transaction", CompanyName);
                            return;
                        }
                    }
                    StrAction = "Update";     
                }

                if (SW.ValidateForm(this))
                {
                    if (IssueType == "Shearing Request")
                    {
                        String ItemCode;
                        Double StockQty, IssueQty;
                        StockQty = 0; IssueQty = 0;
                        for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
                        {
                            ItemCode = Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value);
                            StockQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);
                            IssueQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[8].Value);

                            if (IssueQty > StockQty)
                            {
                                MessageBox.Show("Available Stock for Item " + ItemCode + " is : " + StockQty, SW.strCompanyName);
                                //GrdMatIssue.Rows[i].Cells[6].Value = "0.00";
                            }
                            else
                            {
                                if (SW.SWGridValidate(GrdMatIssue))
                                {
                                    if (IssueType != "Shearing Request")
                                    {
                                        if (ChkInnerQty() == false)
                                        {
                                            return;
                                        }
                                        //if (ChkInnerQtyLOt() == false)
                                        //{
                                        //    return;
                                        //}  

                                        if (ChkInnerStockQty() == false)
                                        {
                                            return;
                                        }
                                    }
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {                                       
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        if (SW.SWGridValidate(GrdMatIssue))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                if (CmbIssueType.Text != "Process Request")
                                {
                                    if (ChkInnerStockQty() == false)
                                    {
                                        return;
                                    }
                                }
                                //if (ChkInnerQtyLOt() == false)
                                //{
                                //    return;
                                //}  
                                ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Material Issue");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    GrdMatIssue.Rows.Clear();
                    SW.SWCntrlsClear(this);                               
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtReqNo.Focus();
                    IssueType = "Against Request";

                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbIssueType.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("MaterialIss");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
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
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MaterialIss");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MaterialIss");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Stores", "Material Issue");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value));
                        TxtLocationName.Text = (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationName"].Value));
                        string sp = (Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtIssueNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1];

                        //spsreq = spreq.Split("/".ToCharArray());
                        CmbIssueType.Enabled = false;
                       
                        //txtReqAccyr.Text = spsreq[1];
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                        TxtReqNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["RequestNo"].Value);
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                        DisplayInnerTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "SelectInn");
                        DisplayInnerLOT(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "SelectLotEdit");
                        TbMatIssue.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbMatIssue.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Stores", "Material Issue");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        DtInc = BL.MatIssSelect("IncNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", MdlAuto.StrAccYear, MdlAuto.SystemIP);
                        DtMaxInc = BL.MatIssSelect("MaxIncNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", MdlAuto.StrAccYear, MdlAuto.SystemIP);

                        if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        {
                            string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                            string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                            if (VarInc != VarIncMax)
                            {
                                MessageBox.Show("Delete  allow only last entry", CompanyName);
                                return;

                            }
                        }

                        DataTable DTPrd = new DataTable();
                        DataTable DtDC = new DataTable();
                        DataTable DtRM = new DataTable();

                        DTPrd = BL.MatIssSelect("ProdOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                        DtDC = BL.MatIssSelect("SCDCOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                        DtRM = BL.MatIssSelect("ShearingRM", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);

                        if (DTPrd.Rows.Count > 0 || DtDC.Rows.Count > 0 || DtRM.Rows.Count > 0)
                        {
                            int VarPrd = Convert.ToInt16(DTPrd.Rows[0]["IncNo"]);
                            int VarDC = Convert.ToInt16(DtDC.Rows[0]["IncNo"]);
                            int VarRM = Convert.ToInt16(DtDC.Rows[0]["IncNo"]);

                            if (VarPrd > 0 || VarDC > 0 || VarRM>0)
                            {
                                MessageBox.Show("This Issue No Move To Another Transaction", CompanyName);
                                return;

                            }
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            String IncNo = SW.SWGet_Name("IncNo", "Tbl_MatIssHd", "IssueNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                            string IssueType = SW.SWGet_Name("IssueType", "Tbl_MatIssHd", "IssueNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                            if (IssueType != "Shearing Request")
                            {
                                DeleteDtData = BL.MatIssSelect("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                            }
                            else
                            {
                                DeleteDtData = BL.MatIssSelect("DeleteNew", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                            }

                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Issue No " + IncNo + " " + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
                                CmbIssueType.Enabled = true;
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

        private void FrmMatIssue_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        
        }

        private void TbMatIssue_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbMatIssue.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    GrdIssueItem.Rows.Clear();
                    GrdMatIssue.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData1.Rows.Clear();
                        GrdIssueItem.Rows.Clear();
                        GrdMatIssue.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        CmbIssueType.Enabled = true;
                        IssueType = "Against Request";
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobCardDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtIssno_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdMatIssue_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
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
                TxtSGrnNo.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSJobCard.Clear();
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.Show(this);
                    CodeGen();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.Show(this);
                    e.Handled = true;
                    CodeGen();
                }
                e.Handled = true;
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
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

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value);
                DRow1["ReceivedQty"] = "0.0";
                DTMain.Rows.Add(DRow1);
            }

            DataTable DT = new DataTable();
            DT = BL.MatReqselectPending("InnerChk", "", "", "", TxtLocationCode.Text, DTMain, DtData1,"","");

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }            
            DTMain.Rows.Clear();
            return ChkQty;
        }

        private bool ChkInnerStockQty()
        {
            //bool ChkInnerStockQty = true;
            //DataTable DT = new DataTable();
            //DT = BL.MatIssInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
            //int row = DT.Rows.Count;
            //if (row > 0)
            //{
            //    if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
            //    {
            //        ChkInnerStockQty = true;
            //    }
            //    else
            //    {
            //        MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //        ChkInnerStockQty = false;
            //    }
            //}
            //else
            //{
            //    ChkInnerStockQty = false;
            //}
            //return ChkInnerStockQty;
            bool ChkInnerStockQty = true;
            DataTable DT = new DataTable();
            DataTable DTV = new DataTable();
            FlwproItemCheck = SW.SWGet_NameThree("LocationCode", "T002_ToolFlowProcessInner", "itemCode", FrmViewNew.ListSubVar2, "LocationCode", "SubContractor", "FirstOpeartion", "1");
            string IssueSc = SW.SWGet_Name("MatIssSC", "Tbl_StoresSettingScreen", "MatIssSC", "Yes");
            string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
            if (IssueSc == "Yes")
            {
                if (FlwproItemCheck == "Subcontractor")
                {
                    String MainInternalWo = "";
                    MainInternalWo = SW.SWGet_Name("InternalWoNo", "ViwMatIssueProject", "ItemCode", FrmViewNew.ListSubVar2);
                    DTV = BL.MatReqselect("ToolMainPartSCDC", TxtReqNo.Text, MainInternalWo, "", FrmViewNew.ListSubVar2, "", "", MdlAuto.SystemIP);
                    if (DTV.Rows.Count > 0)
                    {

                        DT = BL.MatIssInnerStock("PartStockInnerChk", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
                    }
                    else
                    {
                        DT = BL.MatIssInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
                    }

                }
                else
                {
                    DT = BL.MatIssInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
                }
            }
            else
            {
                DT = BL.MatIssInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);

            }
            if (SubAssmlyIssue == "Yes")
            {
                DT = BL.MatIssInnerStock("InnerChkAssm", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
            }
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
            else
            {
                ChkInnerStockQty = false;
            }
            return ChkInnerStockQty;

        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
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

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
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

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobCard_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCard, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnOk_KeyUp(object sender, KeyEventArgs e)
        {
            
           
        }

        private void GrdMatIssue_MouseClick(object sender, MouseEventArgs e)
        {

        }

        private void CmbIssueType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
                TxtReqNo.Clear();
                TxtReqDt.Clear();
                GrdMatIssue.Rows.Clear();


                if (CmbIssueType.Text == "RM Conversion Request")
                {
                    IssueType = "Shearing Request";
                    GrdMatIssue.Columns[0].Visible = false;
                    GrdMatIssue.Columns[1].Visible = false;
                    GrdMatIssue.Columns[16].Visible = false;
                    GrdMatIssue.Columns[6].Visible = true;
                    GrdMatIssue.Columns[7].Visible = true;
                    GrdMatIssue.Columns[10].Visible = true;
                    GrdMatIssue.Columns[11].Visible = true;
                    GrdMatIssue.Columns[12].Visible = true;
                    GrdMatIssue.Columns[13].Visible = true;
                    GrdMatIssue.Columns[14].Visible = true;
                    GrdMatIssue.Columns[17].Visible = true;
                    GrdMatIssue.Columns[8].ReadOnly = false;
                    GrdMatIssue.Columns[8].HeaderText = "Issue Qty";
                    
                }
                else if (CmbIssueType.Text == "Process Request")
                {
                    IssueType = CmbIssueType.Text;
                    GrdMatIssue.Columns[0].Visible = false;
                    GrdMatIssue.Columns[1].Visible = false;
                    GrdMatIssue.Columns[16].Visible = false;
                    GrdMatIssue.Columns[6].Visible = false;
                    GrdMatIssue.Columns[7].Visible = false;
                    GrdMatIssue.Columns[10].Visible = false;
                    GrdMatIssue.Columns[11].Visible = false;
                    GrdMatIssue.Columns[12].Visible = false;
                    GrdMatIssue.Columns[13].Visible = false;
                    GrdMatIssue.Columns[14].Visible = false;
                    GrdMatIssue.Columns[16].Visible = true;
                    GrdMatIssue.Columns[17].Visible = false;
                    GrdMatIssue.Columns[8].ReadOnly = true;
                    GrdMatIssue.Columns[8].HeaderText = "JobCard Qty";
                }
                else
                {
                    IssueType = CmbIssueType.Text;
                    GrdMatIssue.Columns[0].Visible = true;
                    GrdMatIssue.Columns[1].Visible = true;
                    GrdMatIssue.Columns[16].Visible = true;
                    GrdMatIssue.Columns[6].Visible = false;
                    GrdMatIssue.Columns[7].Visible = false;
                    GrdMatIssue.Columns[10].Visible = false;
                    GrdMatIssue.Columns[11].Visible = false;
                    GrdMatIssue.Columns[12].Visible = false;
                    GrdMatIssue.Columns[13].Visible = false;
                    GrdMatIssue.Columns[14].Visible = false;
                    GrdMatIssue.Columns[17].Visible = false;
                    GrdMatIssue.Columns[8].ReadOnly =true;
                    GrdMatIssue.Columns[8].HeaderText = "JobCard Qty";
                }
            }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }
        
        private void GrdIssueItem_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 12)
            {
                string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdIssueItem.CurrentRow.Cells[2].Value));
                if (a == "Yes")
                {
                    LotNoRequired();
                }
                else
                {
                    return;
                }
            }
        }

        private void FillInnerGridlot(DataTable DataTab, String st)
        {
            //int selectedRow = GrdLot.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtDatalot")
            {
                 GrdLot.Rows.Clear();
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtDatalot.Rows[inti]["PartCode"].ToString() == (TxtLotItemCode.Text)))
                    {
                        GrdLot.Rows.Add();
                        GrdLot.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GrnNo"].ToString();
                        GrdLot.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["LotNo"].ToString();
                        GrdLot.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["LotQty"].ToString();
                        GrdLot.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BarCode"].ToString();
                        GrdLot.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["ScannedBarcode"].ToString();
                        GrdLot.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReceivedQty"].ToString();
                        GrdLot.Rows[intr].Cells[6].Value = true;
                        intr += 1;
                    }
                }
            }
            
        }
        private void FillInnerGridlotEdit(DataTable DataTab, String st)
        {
            //int selectedRow = GrdLot.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "D1")
            {
                GrdLot.Rows.Clear();
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                string Itemcode = Convert.ToString(GrdIssueItem.CurrentRow.Cells[2].Value);
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((D1.Rows[inti]["PartCode"].ToString() == (Itemcode)))
                    {
                        GrdLot.Rows.Add();
                        GrdLot.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GrnNo"].ToString();
                        GrdLot.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["LotNo"].ToString();
                        GrdLot.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["LotQty"].ToString();
                        GrdLot.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BarCode"].ToString();
                        GrdLot.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["ScannedBarcode"].ToString();
                        GrdLot.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReceivedQty"].ToString();
                        GrdLot.Rows[intr].Cells[6].Value = true;
                        txtLottotal.Text = DataTab.Rows[inti]["ReceivedQty"].ToString();
                        intr += 1;
                    }
                }
            }

        }
        private bool ChkInnerData(DataTable DataTab, String st, string RetCode)
        {

            bool ChkInnerData = false;

         
                String str = null;
                str = DataTab.ToString();
                if (st == "DtDatalot")
                {
                    GrdLot.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtDatalot.Rows[inti]["PartCode"].ToString() == (TxtLotItemCode.Text)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            

            return ChkInnerData;

        }
       
        public void LotNoRequired()
        {
            if (IssueType == "Against Request")
            {
                PnlLot.Visible = true;
                PnlLot.BringToFront();

                DataTable dt = new DataTable();
                dt.Rows.Clear();
                PnlLot.Visible = true;
                PnlLot.BringToFront();
                TxtLotItemCode.Text = Convert.ToString(GrdIssueItem.CurrentRow.Cells[2].Value);
                TxtlotItemName.Text = Convert.ToString(GrdIssueItem.CurrentRow.Cells[3].Value);
                TxtLotQty.Text = Convert.ToString(GrdIssueItem.CurrentRow.Cells[9].Value);
                if (StrAction == "Update")
                {
                    dt = D1;

                    if (D1.Rows.Count >= 0)
                    {
                        FillInnerGridlotEdit(D1, "D1");
                    }
                    //    for (int i = 0; i < dt.Rows.Count; i++)
                    //    {
                    //        if ((dt.Rows[i]["PartCode"].ToString() == (TxtLotItemCode.Text)))
                    //        {
                    //            GrdLot.Rows.Add();
                    //            GrdLot.Rows[i].Cells[0].Value = dt.Rows[i]["GrnNo"].ToString();
                    //            GrdLot.Rows[i].Cells[1].Value = dt.Rows[i]["LotNo"].ToString();
                    //            GrdLot.Rows[i].Cells[2].Value = dt.Rows[i]["Qty"].ToString();
                    //            GrdLot.Rows[i].Cells[3].Value = dt.Rows[i]["BarCode"].ToString();
                    //            GrdLot.Rows[i].Cells[4].Value = dt.Rows[i]["ScannedBarcode"].ToString();
                    //            GrdLot.Rows[i].Cells[5].Value = dt.Rows[i]["ReceivedQty"].ToString();
                    //            GrdLot.Rows[i].Cells[6].Value = true;
                    //        }
                    //    }
                    //}

                }
                else
                {
                    if (ChkInnerData(DtDatalot, "DtDatalot", TxtLotItemCode.Text) == true)
                    {
                        FillInnerGridlot(DtDatalot, "DtDatalot");
                    }
                    else
                    {
                        dt = BL.MatIssSelect("LOT", TxtSGrnNo.Text, TxtSJobCard.Text, TxtLotItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear, MdlAuto.SystemIP);

                        if (dt.Rows.Count >= 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[i].Cells[0].Value = dt.Rows[i]["GrnNo"].ToString();
                                GrdLot.Rows[i].Cells[1].Value = dt.Rows[i]["LotNo"].ToString();
                                GrdLot.Rows[i].Cells[2].Value = dt.Rows[i]["Qty"].ToString();
                                GrdLot.Rows[i].Cells[3].Value = dt.Rows[i]["BarCode"].ToString();
                                //GrdLot.Rows[i].Cells[4].Value = dt.Rows[i]["ScannedBarcode"].ToString();
                                //GrdLot.Rows[i].Cells[5].Value = dt.Rows[i]["ReceivedQty"].ToString();
                            }
                        }
                    }
                }
            }
            if (IssueType == "Shearing Request")
            {
                PnlLot.Visible = true;
                PnlLot.BringToFront();

                DataTable dt = new DataTable();
                PnlLot.BringToFront();
                PnlLot.Visible = true;
                
                TxtLotItemCode.Text = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                TxtlotItemName.Text = Convert.ToString(GrdMatIssue.CurrentRow.Cells[5].Value);
                TxtLotQty.Text = Convert.ToString(GrdMatIssue.CurrentRow.Cells[8].Value);
                dt.Rows.Clear();
                if (StrAction == "Update")
                {
                    dt = D1;
                    if (dt.Rows.Count >= 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLot.Rows.Add();
                            GrdLot.Rows[i].Cells[0].Value = dt.Rows[i]["GrnNo"].ToString();
                            GrdLot.Rows[i].Cells[1].Value = dt.Rows[i]["LotNo"].ToString();
                            GrdLot.Rows[i].Cells[2].Value = dt.Rows[i]["Qty"].ToString();
                            GrdLot.Rows[i].Cells[3].Value = dt.Rows[i]["BarCode"].ToString();
                            GrdLot.Rows[i].Cells[4].Value = dt.Rows[i]["ScannedBarcode"].ToString();
                            GrdLot.Rows[i].Cells[5].Value = dt.Rows[i]["ReceivedQty"].ToString();
                        }
                    }
                }
                else
                {
                    dt = BL.MatIssSelect("LOT", TxtSGrnNo.Text, TxtSJobCard.Text, TxtLotItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear, MdlAuto.SystemIP);
                    if (dt.Rows.Count >= 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLot.Rows.Add();
                            GrdLot.Rows[i].Cells[0].Value = dt.Rows[i]["GrnNo"].ToString();
                            GrdLot.Rows[i].Cells[1].Value = dt.Rows[i]["LotNo"].ToString();
                            GrdLot.Rows[i].Cells[2].Value = dt.Rows[i]["Qty"].ToString();
                            GrdLot.Rows[i].Cells[3].Value = dt.Rows[i]["BarCode"].ToString();
                            //GrdLot.Rows[i].Cells[4].Value = dt.Rows[i]["ScannedBarcode"].ToString();
                            //GrdLot.Rows[i].Cells[5].Value = dt.Rows[i]["ReceivedQty"].ToString();
                        }
                    }
                
                }


               
            }

        }

        private void btnLotCancel_Click(object sender, EventArgs e)
        {
            GrdLot.Rows.Clear();
            PnlLot.Visible = false;
            PnlLot.SendToBack();
        }

        private void GrdLot_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if(GrdLot.CurrentCell.ColumnIndex==6)
            {
                if (Convert.ToBoolean(GrdLot.CurrentRow.Cells[6].Value) == true)
                {
                    GrdLot.CurrentRow.Cells[5].ReadOnly = true;
                }
                else
                {
                    GrdLot.CurrentRow.Cells[5].ReadOnly = false;
                }
            }
        }
         public void Total()
        {
            double s = 0.00;
            if (GrdLot.Rows.Count > 0)
            {

                for (int i = 0; i < GrdLot.Rows.Count; i++)
                {
                   
                    if (Convert.ToBoolean(GrdLot.Rows[i].Cells[6].Value) == true)
                    {
                        s = s + Convert.ToDouble(GrdLot.Rows[i].Cells[5].Value);
                    }
                    else
                    {
                        
                    }
                }
            }
            txtLottotal.Text = s.ToString();
        }

         private void GrdLot_Validated(object sender, EventArgs e)
         {
             Total();
          
         }

         private void GrdLot_CellLeave(object sender, DataGridViewCellEventArgs e)
         {
             
         }

         private void GrdLot_CellEndEdit(object sender, DataGridViewCellEventArgs e)
         {
             Total();
             if (GrdLot.CurrentCell .ColumnIndex == 4)
             {
                 if (Convert.ToString(GrdLot.CurrentRow.Cells[3].Value) != Convert.ToString(GrdLot.CurrentRow.Cells[4].Value))
                 {
                     MessageBox.Show("Barcode Mismatched");
                     GrdLot.CurrentRow.Cells[4].Value = "";
                 }
                 else
                 {
                   (GrdLot.CurrentRow.Cells[6].Value) = true;
                   GrdLot.CurrentRow.Cells[5].ReadOnly = false;
                 }

             }
         }
         private void InnerDataDelLot(DataTable DT1)
         {
             int j = 0;
             j = DT1.Rows.Count;
             string ItemCode = Convert.ToString(GrdIssueItem.CurrentRow.Cells[2].Value);
             if ((j > 0))
             {
                 while ((j > 0))
                 {

                     if ((DtDatalot.Rows[j - 1]["PartCode"].ToString() == ItemCode))
                     {
                         DtDatalot.Rows.Remove(DtDatalot.Rows[j - 1]);
                     }
                     j -= 1;
                 }
             }
         }

         private void btnLotOk_Click(object sender, EventArgs e)
         {
             try
             {
                 
                 if (Convert.ToDouble(txtLottotal.Text) - Convert.ToDouble(TxtLotQty.Text) != 0)
                 {
                     MessageBox.Show("Quantity MisMatched");
                     return;
                 }
                // DataTable DtDatalot = new DataTable();
                 DataRow DRow1 = null;

                 if (CmbIssueType.Text == "RM Conversion Request")
                 {
                     InnerDataDelLot1(DtDatalot);
                 }
                 else
                 {
                     InnerDataDelLot(DtDatalot);
                 }
                 
                 for (int i = 0; i < GrdLot.Rows.Count; i++)
                 {

                     if (Convert.ToBoolean(GrdLot.Rows[i].Cells[6].Value)==true)
                     {
                         DRow1 = DtDatalot.NewRow();
                         DRow1["GrnNo"] = Convert.ToString(GrdLot.Rows[i].Cells[0].Value);
                         DRow1["LotNo"] = Convert.ToString(GrdLot.Rows[i].Cells[1].Value);
                         DRow1["LotQty"] = Convert.ToDouble(GrdLot.Rows[i].Cells[2].Value);
                         DRow1["BarCode"] = Convert.ToString(GrdLot.Rows[i].Cells[3].Value);
                         DRow1["ScannedBarcode"] = Convert.ToString(GrdLot.Rows[i].Cells[4].Value);
                         DRow1["ReceivedQty"] = Convert.ToDouble(GrdLot.Rows[i].Cells[5].Value);
                         DRow1["PartCode"] = TxtLotItemCode.Text;
                         DtDatalot.Rows.Add(DRow1);
                     }
                 }
                 DtAllocate2 = DtDatalot;
                 PnlLot.Visible = false;
                 PnlLot.SendToBack();
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }  
         }

         private void Add_Click(object sender, EventArgs e)
         {

         }

         private void s(object sender, EventArgs e)
         {

         }

         private void PnlLot_Paint(object sender, PaintEventArgs e)
         {

         }

         private void ChkEndBit_CheckedChanged(object sender, EventArgs e)
         {

         }

         private void GrdCutBit_CellEndEdit(object sender, DataGridViewCellEventArgs e)
         {
             Double a = 0.0;
             Double count = 0.0;

             for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
             {
                 count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                 if (count > Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value))
                 {
                     MessageBox.Show("Req Qty Should not be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     GrdCutBit.Rows[i].Cells[5].Value = "0.00";
                     GrdCutBit.Rows[i].Cells[5].Selected = true;
                     return;
                 }
                 a = a + count;
             }
             TxtCutBitTotalQty.Text = a.ToString(); 
         }

         private void GrdCutBit_CellEnter(object sender, DataGridViewCellEventArgs e)
         {
             Double a = 0.0;
             Double count = 0.0;

             for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
             {
                 count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                 if (count > Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value))
                 {
                     MessageBox.Show("Req Qty Should not be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     GrdCutBit.Rows[i].Cells[5].Value = "0.00";
                     GrdCutBit.Rows[i].Cells[5].Selected = true;
                     return;
                 }
                 a = a + count;
             }
             TxtCutBitTotalQty.Text = a.ToString(); 
         }

         private void CutBitDataDel(DataTable DT2)
         {
             try
             {
                 string VntSchNo;
                 VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtIssueNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                 int j = 0;
                 j = DT2.Rows.Count;
                 if ((j > 0))
                 {
                     while ((j > 0))
                     {
                         string MachineCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                         if ((DtData72.Rows[j - 1]["IssueNo"].ToString() == VntSchNo & DtData72.Rows[j - 1]["ReqNo"].ToString() == TxtCutBitReqNo.Text & (DtData72.Rows[j - 1]["ItemCode"].ToString() == TxtCutBitItemCode.Text)))
                         {
                             DtData72.Rows.Remove(DtData72.Rows[j - 1]);
                         }
                         j -= 1;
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
         public void DataTable_CutBit()
         {
             try
             {
                 string com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
                 CutBitDataDel(DtData72);
                 int j = 0;
                 for (int i = 0; i < GrdCutBit.RowCount - 1; i++)
                 {
                     if (Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value) > 0)
                     {
                         DRow72 = DtData72.NewRow();
                         DRow72["IssueNo"] = Convert.ToString(com);
                         DRow72["ItemCode"] = Convert.ToString(TxtCutBitItemCode.Text);
                         DRow72["ReqNo"] = TxtCutBitReqNo.Text;
                         DRow72["Length"] = Convert.ToString(GrdCutBit.Rows[i].Cells[2].Value);
                         DRow72["Width"] = Convert.ToString(GrdCutBit.Rows[i].Cells[3].Value);
                         DRow72["StockQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[4].Value);
                         DRow72["IssueQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[5].Value);
                         DRow72["SlNo"] = Convert.ToInt16(j + 1);
                         if (CmbIssueType.Text == "RM Conversion Request")
                         {
                             DRow72["RowNo"] = Convert.ToInt16(GrdMatIssue.CurrentCell.RowIndex + 1);
                         }
                         else
                         {
                             DRow72["RowNo"] = Convert.ToInt16(GrdIssueItem.CurrentCell.RowIndex + 1);
                         }
                         DtData72.Rows.Add(DRow72);
                         DtAllocate72 = DtData72;
                         j = j + 1;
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
         private void BtnCutBitOK_Click(object sender, EventArgs e)
         {
             try
             {
                 Double ReqQty = Convert.ToDouble(TxtCutBitReqQty.Text);
                 Double count = 0.0;
                 Double a = 0.0;

                 for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
                 {
                     count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                     a = a + count;
                 }
                 TxtCutBitTotalQty.Text = a.ToString();
                 if (ReqQty == a)
                 {
                     DataTable_CutBit();
                     GrpCutBit.SendToBack();
                     GB1.Visible = true;
                     GB2.Visible = true;
                     GB3.Visible = true;
                     GB4.Visible = false;
                     GrpCutBit.Visible = false;
                 }
                 else
                 {
                     MessageBox.Show("Request and Toatl Quantity Mismatch::" + a, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     GrdCutBit.CurrentRow.Cells[5].Selected = true;
                 }
             Skip:
                 return;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             } 
         }

         private void BtnCutBitCancel_Click(object sender, EventArgs e)
         {
             try
             {
                 GrdCutBit.Rows.Clear();
                 GrpCutBit.SendToBack();
                 //GB1.Visible = true;
                 //GB2.Visible = true;
                 GB4.Visible = true;
                 GrpCutBit.Visible = false;
                 SW.SWRowHeaderNo(GrdCutBit);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         public void DisplayMatreqDtTable1(string FlagType, string ReqNo)
         {
             try
             {
                 DataTable DtGrd = new DataTable();
                 DtGrd = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);

                 if (DtGrd.Rows.Count > 0)
                 {
                     GrdMatIssue.Rows.Clear();
                     for (int i = 0; i < DtGrd.Rows.Count; i++)
                     {
                         GrdMatIssue.Rows.Add();
                         GrdMatIssue.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobInitiationNo"].ToString();
                         GrdMatIssue.Rows[i].Cells[3].Value = DtGrd.Rows[i]["ItemCode"].ToString();
                         GrdMatIssue.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                         GrdMatIssue.Rows[i].Cells[5].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                         GrdMatIssue.Rows[i].Cells[8].Value = DtGrd.Rows[i]["ProductionQty"].ToString();
                         GrdMatIssue.Rows[i].Cells[9].Value = DtGrd.Rows[i]["UOM"].ToString();
                         GrdMatIssue.Rows[i].Cells[10].Value = DtGrd.Rows[i]["ReqFor"].ToString();
                         GrdMatIssue.Rows[i].Cells[12].Value = DtGrd.Rows[i]["Remarks"].ToString();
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

         public void DisplayMatreqInnerTable1(string FlagType, string ReqNo)
         {
             try
             {
                 DtDataReq = BL.MatReqselect(FlagType, ReqNo, "", "", "", "", "", MdlAuto.SystemIP);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         //private void TxtIssueDt_TextChanged(object sender, EventArgs e)
         //{

         //}

         private void InnerDataDelLot1(DataTable DT1)
         {
             int j = 0;
             j = DT1.Rows.Count;
             string ItemCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
             if ((j > 0))
             {
                 while ((j > 0))
                 {

                     if ((DtDatalot.Rows[j - 1]["PartCode"].ToString() == ItemCode))
                     {
                         DtDatalot.Rows.Remove(DtDatalot.Rows[j - 1]);
                     }
                     j -= 1;
                 }
             }
         }

         private void textBox1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                 {
                     Callsearch("ChildItem");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                     FrmV.ShowDialog(this);
                 }
                 else
                 {
                     MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     return;
                 }
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }  
         }

         private void textBox1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("ChildItem");
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                         FrmV.ShowDialog(this);
                     }
                     else
                     {
                         e.SuppressKeyPress = false;
                         e.Handled = true;
                     }
                 }
                 else
                 {
                     MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     return;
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

         private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                 {
                     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                     {
                         Callsearch("ChildItem");
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaterialIssue");
                         FrmV.ShowDialog(this);
                         e.Handled = true;
                     }
                 }
                 else
                 {
                     MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     return;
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

         private void textBox1_TextChanged(object sender, EventArgs e)
         {
             FillGrid3();
         }

         private void FillGrid3()
         {
             //GrdOperation.Rows.Clear();
             DataTable DTFill = new DataTable();
             DTFill = BL.MatIssSelect("FillGridNew", TxtSGrnNo.Text, TxtSJobCard.Text, textBox1.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear, MdlAuto.SystemIP);

             int row = DTFill.Rows.Count;
             if (row > 0)
             {
                 GrdOperation.AutoGenerateColumns = false;
                 GrdOperation.DataSource = DTFill;
                 SW.SWRowHeaderNo(GrdOperation);
             }
             else
             {
                 GrdOperation.AutoGenerateColumns = false;
                 GrdOperation.DataSource = DTFill;
                 GrdOperation.Refresh();
             }


         }

    }
}
