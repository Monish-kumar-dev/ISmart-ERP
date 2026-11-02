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
    public partial class FrmReworkMatIssue : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        int _intIncNo;
        String StrAction, ErrorResult;
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtDataReq = new DataTable();
        DataRow DRow1;
        Boolean ChkStFlag = true;

        public FrmReworkMatIssue()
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

         
                
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StockQuantity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IssueQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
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
            GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.ReworkMatIssueselect("FillGrid", TxtSGrnNo.Text, TxtSLocCode.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text,TxtSJobCard.Text);
            //GrdOperation.DataSource = DTFill;
            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["ReworkIssueNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DTFill.Rows[i]["RequestNo"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["ItemCode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DTFill.Rows[i]["ItemName"].ToString();
                    GrdOperation.Rows[i].Cells[4].Value = DTFill.Rows[i]["LocationCode"].ToString();
                    GrdOperation.Rows[i].Cells[5].Value = DTFill.Rows[i]["LocationName"].ToString();
                }
            }
        }

        private void FillGrid1()
        {
            GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.MatIssSelect("FillShow", TxtSGrnNo.Text, TxtSJobCard.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text, MdlAuto.StrAccYear,MdlAuto.SystemIP);
            //GrdOperation.DataSource = DTFill;
            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["IssueNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DTFill.Rows[i]["RequestNo"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["ItemCode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DTFill.Rows[i]["ItemName"].ToString();
                    GrdOperation.Rows[i].Cells[4].Value = DTFill.Rows[i]["LocationCode"].ToString();
                    GrdOperation.Rows[i].Cells[5].Value = DTFill.Rows[i]["LocationName"].ToString();
                }
            }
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
                        _intIncNo = SW.SWGetMaxCode("tbl_ReworkMatIssueHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                        TxtIssueNo.Text ="RMI"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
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
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("IssueNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperationName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["IssueNo"] = Convert.ToString(com);
                DRow["JobCardNo"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[1].Value);
                DRow["ItemName"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[2].Value);
                DRow["OperationCode"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value);
                DRow["OperationName"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[4].Value);
                DRow["Quantity"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[5].Value);
                DRow["Uom"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[6].Value);
                DRow["Remarks"] = Convert.ToString(GrdMatIssue.Rows[i].Cells[8].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate1 = DtData1;
            DtInsert = BL.ReworkMatIss(com.ToString(), TxtIssueDt.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtReqNo.Text,SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, TxtLocationCode.Text);
         
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Issue No  : " + TxtIssueNo.Text.Substring(3) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                GrdIssueItem.Rows.Clear();
                GrdMatIssue.Rows.Clear();
                SW.SWCntrlsClear(this);                
                SW.SetFunctionalrights("Stores", "Rework Material Issue");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen(); 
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
                string StrQry = "";
                switch (_strOpt)
                {
                    case "MaterialIss":
                        StrQry = "select distinct a.ReworkIssueNo,a.ReworkIssueDate,a.RequestNo from Tbl_ReworkMatIssueHd a inner join Tbl_ReworkMatIssueDt b on a.ReworkIssueNo=b.ReworkIssueNo  where a.LocationCode='" + TxtSLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ReworkIssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            StrQry = StrQry + "and B.ItemCode='" + TxtSItemCode.Text + "'";
                        }
                        if (!string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            StrQry = StrQry + "and B.JobCardNo='" + TxtSJobCard.Text + "'";
                        }

                        SW.SWComSearch(StrQry, "MaterialIss", "A.ReworkIssueNo", "A.ReworkIssueDate", this, "where", "ReworkIssue No", "ReworkIssue Date", "Desc", "a.RequestNo", "Request No", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_ReworkMatIssueHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Requisition":
                        SW.SWComSearch("Select distinct a.RequestNo,a.RequestDate from ViwReworkMatRequest a where a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode = '" + TxtLocationCode.Text + "'", "Requisition", "a.RequestNo", "a.RequestDate", this, "where", "Requisition No", "Requisition Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SItem":
                        StrQry = "select distinct b.ItemCode,c.Itemname from Tbl_ReworkMatIssueHd a inner join Tbl_ReworkMatIssueDt b on a.ReworkIssueNo=b.ReworkIssueNo inner join viwitemdetails c on b.Itemcode=c.Itemcode where a.LocationCode='" + TxtSLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ReworkIssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            StrQry = StrQry + "and b.ItemCode='" + TxtSItemCode.Text + "'";
                        }
                        if (!string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            StrQry = StrQry + "and B.ReworkIssueNo='" + TxtSGrnNo.Text + "'";
                        }

                        SW.SWComSearch(StrQry, "SItem", "b.ItemCode", "c.Itemname", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "SJobCard":
                        StrQry = "select distinct b.JobcardNo from Tbl_ReworkMatIssueHd a inner join Tbl_ReworkMatIssueDt b on a.ReworkIssueNo=b.ReworkIssueNo  where  a.LocationCode='" + TxtSLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ReworkIssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            StrQry = StrQry + "and B.ItemCode='" + TxtSItemCode.Text + "'";
                        }
                        if (!string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            StrQry = StrQry + "and B.ReworkIssueNo='" + TxtSGrnNo.Text + "'";
                        }

                        SW.SWComSearch(StrQry, "SJobCard", "b.JobcardNo", "", this, "where", "Jobcard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MaterialIss":
                    TxtSGrnNo.Text = FrmView.listvar;
                    break;

                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    TxtReqNo.Focus();
                    break;

                case "SJobCard":
                    TxtSJobCard.Text = FrmView.listvar;
                    break;

                case "SItem":
                    TxtSItemCode.Text = FrmView.listvar;
                    TxtSItemName.Text = FrmView.ListSubVar;
                    break;

                case "SLocation":
                    TxtSLocCode.Text = FrmView.listvar;
                    TxtSLocName.Text = FrmView.ListSubVar;
                    break;


                case "Requisition":
                    string sp = FrmView.listvar;
                    TxtReqNo.Text = FrmView.listvar;
                    TxtReqDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    DisplayMatreqDtTable("SelectDtReq", FrmView.listvar);
                    DisplayMatreqInnerTable("SelectInnReq", FrmView.listvar);

                    break;
            }
        }

        public void DisplayMatreqInnerTable(string FlagType, string ReqNo)
        {
            try
            {
                DtDataReq = BL.ReworkMatIssueselect(FlagType, ReqNo, "", "", "", "", MdlAuto.SystemIP);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            //try
            //{
            //    DataTable DtDataReq = new DataTable();
            //    DtDataReq = BL.ReworkMatIssueselect(FlagType, ReqNo, "", "", "", "", MdlAuto.SystemIP);
            //    if (DtDataReq.Rows.Count > 0)
            //    {
            //        GrdIssueItem.Rows.Clear();
            //        for (int i = 0; i < DtDataReq.Rows.Count; i++)
            //        {
            //            GrdIssueItem.Rows.Add();
            //            GrdIssueItem.Rows[i].Cells[0].Value = DtDataReq.Rows[i]["ItemCode"].ToString();
            //            GrdIssueItem.Rows[i].Cells[1].Value = DtDataReq.Rows[i]["ItemName"].ToString();
            //            GrdIssueItem.Rows[i].Cells[2].Value = DtDataReq.Rows[i]["ReqQty"].ToString();
            //            GrdIssueItem.Rows[i].Cells[3].Value = DtDataReq.Rows[i]["StockQuantity"].ToString();
            //            GrdIssueItem.Rows[i].Cells[4].Value = DtDataReq.Rows[i]["IssueQty"].ToString();
            //            GrdIssueItem.Rows[i].Cells[5].Value = DtDataReq.Rows[i]["UOM"].ToString();
            //       }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
                DtGrd = BL.ReworkMatIssueselect(FlagType, ReqNo, "", "", "", "", MdlAuto.SystemIP);
                if (DtGrd.Rows.Count > 0)
                {
                    GrdMatIssue.Rows.Clear();
                    for (int i = 0; i < DtGrd.Rows.Count; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobCardNo"].ToString();
                        GrdMatIssue.Rows[i].Cells[1].Value = DtGrd.Rows[i]["FGCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[2].Value = DtGrd.Rows[i]["ItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DtGrd.Rows[i]["OperationCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = DtGrd.Rows[i]["RetItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[5].Value = DtGrd.Rows[i]["ReqQty"].ToString();
                        GrdMatIssue.Rows[i].Cells[6].Value = DtGrd.Rows[i]["UOM"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value = DtGrd.Rows[i]["Remarks"].ToString();

                        GrdMatIssue.Rows[i].Cells[9].Value = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", DtGrd.Rows[i]["JobCardNo"].ToString());
                        GrdMatIssue.Rows[i].Cells[10].Value = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", DtGrd.Rows[i]["JobCardNo"].ToString());
                        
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
                        GrdMatIssue.Columns[14].Visible = false;
                        GrdMatIssue.Columns[7].HeaderText = "Issue Qty";
                        //GrdMatIssue.Rows[i].Cells[2].Value = DtGrd.Rows[i]["Type"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DtGrd.Rows[i]["MatCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = DtGrd.Rows[i]["MatName"].ToString();
                        if (ReqType == "Labour")
                        {
                            GrdMatIssue.Rows[i].Cells[5].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_CustItemStock", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString(),"CustCode",CustomerCode.ToString());
                        }
                        else
                        {
                            GrdMatIssue.Rows[i].Cells[5].Value = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        }
                        GrdMatIssue.Rows[i].Cells[6].Value = DtGrd.Rows[i]["PndQty"].ToString();
                        GrdMatIssue.Rows[i].Cells[7].Value ="0.00";
                        GrdMatIssue.Rows[i].Cells[8].Value = DtGrd.Rows[i]["Uom"].ToString();
                        GrdMatIssue.Rows[i].Cells[9].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[10].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[11].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        GrdMatIssue.Rows[i].Cells[12].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString());
                        double Length, Width, Thickness, Density, IssQty, Area;
                        Area = 0.00;
                        Length = Convert.ToDouble(SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Width = Convert.ToDouble(SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Thickness = Convert.ToDouble(SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["MatCode"].ToString()));
                        IssQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[6].Value);
                        Area = Length * Width * Thickness * Density * IssQty;
                        GrdMatIssue.Rows[i].Cells[13].Value = Area;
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
                        Callsearch("Requisition");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Requisition");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
                    FrmV.Show(this);
                    e.Handled = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Requisition");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{

                e.Handled = true;

                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtIssueDt);
                //        }
                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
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
            try
            {
                LblDate.Visible = false;
                if (TxtIssueDt.Text != "")
                {
                    if (TxtIssueDt.TextLength < 10)
                    {
                        SW.IsDate(TxtIssueDt.Text);
                        TxtIssueDt.Clear();
                        TxtIssueDt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
            e.Handled = true;

                //try
                //{
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtReqDt);
                //        }
                //        else
                //        {
                //            e.Handled = true;
                //        }
                //    }
                //    else
                //    {
                //        e.Handled = false;
                //    }
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtIssueDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                DataTable DT = BL.ReworkMatIssueselect("SelectHd", IssueNo, "", "", "", "", "");          
                if (DT.Rows.Count>0)
                {
                    TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DT.Rows[0]["ReworkIssueDate"]) == "")
                    {
                        TxtIssueDt.Text = "";
                    }
                    else
                    {
                        TxtIssueDt.Text = Convert.ToDateTime(DT.Rows[0]["ReworkIssueDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtReqNo.Text = DT.Rows[0]["RequestNo"].ToString();
                    if (Convert.ToString(DT.Rows[0]["RequestDate"]) == "")
                    {
                        TxtReqDt.Text = "";
                    }
                    else
                    {
                        TxtReqDt.Text = Convert.ToDateTime(DT.Rows[0]["RequestDate"]).ToString("dd/MM/yyyy");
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
                DT = BL.ReworkMatIssueselect("SelectDtSave", IssueNo, "", "", "", "", "");  
                int row = DT.Rows.Count;
                if (row>0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdMatIssue.Rows.Add();
                        GrdMatIssue.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                        GrdMatIssue.Rows[i].Cells[1].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdMatIssue.Rows[i].Cells[3].Value = DT.Rows[i]["OperationCode"].ToString();
                        GrdMatIssue.Rows[i].Cells[4].Value = DT.Rows[i]["OperationName"].ToString();
                        GrdMatIssue.Rows[i].Cells[5].Value = DT.Rows[i]["Quantity"].ToString();
                        GrdMatIssue.Rows[i].Cells[6].Value = DT.Rows[i]["Uom"].ToString();
                        GrdMatIssue.Rows[i].Cells[8].Value = DT.Rows[i]["Remarks"].ToString();
                        //GrdMatIssue.Rows[i].Cells[9].Value = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", DT.Rows[i]["JobCardNo"].ToString());
                        //GrdMatIssue.Rows[i].Cells[10].Value = SW.SWGet_Name("JobCardType", "ViwJobcard", "SubAssJobCardNo", DT.Rows[i]["JobCardNo"].ToString());
                        //GrdMatIssue.Rows[i].Cells[10].Value = DT.Rows[i]["JobCardType"].ToString();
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
                DtData1 = BL.ReworkMatIssueselect(Type, IssueNo, "", "", "", "", "");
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
            if (GrdMatIssue.RowCount > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
        }

        private void GrdMatIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdMatIssue.RowCount > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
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

        private void GrdMatIssue_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatIssue.CurrentCell.ColumnIndex == 7)
                {
                    bool Flag = true;
                    //if (BtnSubmit.Text == "&Submit")
                    //{
                    MainVisibleStatus("Disable");
                    TxtJobCardNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value));
                    TxtJobCardDate.Text = Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value);
                    TxtPartNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value));
                    TxtPartName.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[2].Value));

                    var DtData = from row in DtData1.AsEnumerable()
                                 where ((row.Field<string>("Itemcode") == Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value))
                                 && (row.Field<string>("ReworkIssueNo") == Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value)))
                                 select row;

                    if (DtData.Any())
                    {
                        Flag = false;
                    }

                    if (DtData1.Rows.Count >= 1 && Flag == false)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                        Flag = true;
                        return;
                    }
                    else
                    {
                        FillReqInnerGrid(DtDataReq, "DtDataReq");
                    }
                    MainVisibleStatus("Disable");
                    //}
                    //else
                    //{
                    //    MainVisibleStatus("Disable");
                    //    TxtJobCardNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value));
                    //    TxtJobCardDate.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value));
                    //    TxtPartNo.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value));
                    //    TxtPartName.Text = (Convert.ToString(GrdMatIssue.CurrentRow.Cells[4].Value));
                    //    if (DtData1.Rows.Count >= 1)
                    //    {
                    //        FillInnerGrid(DtData1, "DtData1");
                    //    }
                    //    MainVisibleStatus("Disable");
                    //}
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
                if (GrdMatIssue.CurrentRow.Cells[0].Value.ToString() != string.Empty)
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
                            if ((DataTab1.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value)) && (DataTab1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value)) && (DataTab1.Rows[inti]["OperationCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["MaterialCode"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["ItemCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = DataTab1.Rows[inti]["ItemName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[3].Value = DataTab1.Rows[inti]["StockQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab1.Rows[inti]["StockQuantity"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab1.Rows[inti]["IssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab1.Rows[inti]["UOM"].ToString();

                                //if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[10].Value) == "Manufacturing")
                                //{
                                //    GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["MaterialCode"].ToString());
                                //}
                                //else
                                //{
                                //    GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "CustCode", Convert.ToString(GrdMatIssue.CurrentRow.Cells[9].Value), "ItemCode", DataTab1.Rows[inti]["ItemCode"].ToString());
                                //}
                                //if (StrAction == "Update")
                                //{
                                //    string Stk = SW.SWGet_SumQtyTwo("IssueQty", "Tbl_ReworkMatIssueDt1", "IssueNo", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim(), "MaterialCode", DataTab1.Rows[inti]["MaterialCode"].ToString());
                                //    if (!string.IsNullOrEmpty(Stk))
                                //    {
                                //        GrdIssueItem.Rows[intr].Cells[3].Value = Convert.ToDouble(Stk) + Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[3].Value);
                                //    }
                                //}
                                GrdIssueItem.Rows[intr].Cells[6].Value ="";
                                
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
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab1.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab1.Rows[inti]["InnerItemCode"].ToString());
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab1.Rows[inti]["ReqQty"].ToString();
                                //GrdIssueItem.Rows[intr].Cells[7].Value = "0.0";
                                if (Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[5].Value) > Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[6].Value))
                                {
                                    GrdIssueItem.Rows[intr].Cells[7].Value = Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[6].Value);
                                }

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
                            if ((DataTab.Rows[inti]["ReworkIssueNo"].ToString() == TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim()) & (DataTab.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ItemCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ItemName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["StockQuantity"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM"].ToString();

                                if (Convert.ToString(GrdMatIssue.CurrentRow.Cells[10].Value) == "Manufacturing")
                                {
                                    GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "LocationCode", TxtLocationCode.Text, "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                                }
                                else
                                {
                                    GrdIssueItem.Rows[intr].Cells[3].Value = SW.SWGet_SumQtyThree("Quantity", "Tbl_CustItemStock", "LocationCode", TxtLocationCode.Text, "CustCode", Convert.ToString(GrdMatIssue.CurrentRow.Cells[9].Value), "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                                }
                                //if (StrAction == "Update")
                                //{
                                //    string Stk=SW.SWGet_SumQtyTwo("IssueQty", "Tbl_ReworkMatIssueDt1", "IssueNo", TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim(), "MaterialCode", DataTab.Rows[inti]["ItemCode"].ToString());
                                //    if(!string.IsNullOrEmpty(Stk))
                                //    {
                                //        GrdIssueItem.Rows[intr].Cells[3].Value = Convert.ToDouble(Stk) + Convert.ToDouble(GrdIssueItem.Rows[intr].Cells[3].Value);
                                //    }
                                //}

                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Remarks"].ToString();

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
                            if ((DtData1.Rows[inti]["ReworkIssueNo"].ToString() == TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[1].Value = "";
                                GrdIssueItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                                GrdIssueItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueType"].ToString();
                                GrdIssueItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["StockQuantity"].ToString();
                                GrdIssueItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["IssueQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GrdIssueItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["ExpQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                GrdIssueItem.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["EndBit"].ToString();
                                GrdIssueItem.Rows[intr].Cells[12].Value = DataTab.Rows[inti]["Remarks"].ToString();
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
                    String JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                    String PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value);
                    String OperationCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["ReworkIssueNo"].ToString() == IssueNo) & (DtData1.Rows[j - 1]["ItemCode"].ToString() == PartCode))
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
                   Double ss = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[4].Value);
                    if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[4].Value) != 0)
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
                    InnerDataDel(DtData1);                              
                    int count = GrdIssueItem.RowCount;
                    for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                    {
                        if (Convert.ToDouble(GrdIssueItem.Rows[i].Cells[4].Value) > 0)
                        {
                            String com = TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text;
                            DRow1 = DtData1.NewRow();
                            //DRow1["LocationCode"] = TxtLocationCode.Text;
                            //DRow1["IssueNo"] = Convert.ToString(com);
                            //DRow1["JobCardNo"] = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                            //DRow1["FGCode"] = Convert.ToString(GrdMatIssue.CurrentRow.Cells[1].Value);
                            //DRow1["OperationCode"] = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);

                            DRow1["ItemCode"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                            DRow1["ItemName"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[1].Value);
                            DRow1["ReqQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);

                            if (GrdIssueItem.Rows[i].Cells[3].Value == null)
                            {
                                DRow1["StockQuantity"] = 0.00;
                            }
                            else
                            {
                                DRow1["StockQuantity"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[3].Value);
                            }
                            if (GrdIssueItem.Rows[i].Cells[4].Value == null)
                            {
                                DRow1["IssueQty"] = 0.00;
                            }
                            else
                            {
                                DRow1["IssueQty"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[4].Value);
                            }

                            DRow1["Uom"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[5].Value);
                            DRow1["Remarks"] = Convert.ToString(GrdIssueItem.Rows[i].Cells[6].Value);
                            DRow1["SINO"] = Convert.ToInt32(i + 1);

                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }
                    }
                    if (ChkInnerStockQty() == false)
                    {
                        InnerDataDel(DtData1);
                        return;
                    }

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
                //if (GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 8 || GrdIssueItem.CurrentCell.ColumnIndex == 9)
                //{
                //    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "")
                //    {
                //       if(!string.IsNullOrEmpty(Convert.ToString(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[7].Value)))
                //       {
                //            if (Convert.ToDouble(GrdIssueItem.Rows[GrdIssueItem.CurrentRow.Index].Cells[7].Value)>0)
                //            {
                //                CheckStockQtyItemWise(GrdIssueItem.CurrentRow.Index);
                //            }
                //       }
                //    }
                //}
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
                    
                    
                    if (GrdIssueItem.CurrentCell.ColumnIndex==7)
                    {
                        GrdIssueItem.CurrentCell = GrdIssueItem[7, GrdIssueItem.CurrentRow.Index + 1];
                    }
                    else
                    {
                        SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
                    }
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
                StockQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[5].Value);
                IssueQty = Convert.ToDouble(GrdMatIssue.Rows[i].Cells[7].Value);

                if (IssueQty > StockQty)
                {
                    MessageBox.Show("Available Stock in Row No: " + (i + 1) + " is " + StockQty, SW.strCompanyName);
                    //GrdMatIssue.Rows[i].Cells[6].Value = "0.00";
                }
            }
        }

        private void CheckStockQty()
        {
            
            if (ChkStFlag == true)
            {
                String JobCardNo, PartCode, GroupCode, MatCode, CustCode, JobCardType;
                Double StkQty, IssueQty, ReqQty, OldQty;
                StkQty = 0; IssueQty = 0; ReqQty = 0; OldQty = 0;

                for (int i = 0; i < GrdIssueItem.RowCount - 1; i++)
                {
                    JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
                    CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                    JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
                    PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
                    GroupCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[0].Value);
                    MatCode = Convert.ToString(GrdIssueItem.Rows[i].Cells[2].Value);
                    IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                    ReqQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[5].Value);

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
                                GrdIssueItem.Rows[i].Cells[7].Value = "0.00";
                                GrdIssueItem.Rows[i].Cells[7].Value = "";
                                return;
                            }
                        }
                        else if (IssueQty > (StkQty + OldQty))
                        {
                            MessageBox.Show("Available Stock in Row No:" + (i + 1) + " is " + StkQty, SW.strCompanyName);
                            GrdIssueItem.Rows[i].Cells[7].Value = "0.00";
                            return;
                        }
                    }
                }              
            }
        }

        private void CheckStockQtyItemWise(int Rowno)
        {
            String JobCardNo, PartCode, GroupCode, MatCode, CustCode, JobCardType;
            Double StkQty, IssueQty, ReqQty, OldQty;
            StkQty = 0; IssueQty = 0; ReqQty = 0; OldQty = 0;

            JobCardNo = Convert.ToString(GrdMatIssue.CurrentRow.Cells[0].Value);
            CustCode = SW.SWGet_Name("CustCode", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
            JobCardType = SW.SWGet_Name("JobCardType", "ViwJobCard", "SubAssJobCardNo", JobCardNo);
            PartCode = Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value);
            GroupCode = Convert.ToString(GrdIssueItem.Rows[Rowno].Cells[0].Value);
            MatCode = Convert.ToString(GrdIssueItem.Rows[Rowno].Cells[2].Value);
            IssueQty = Convert.ToDouble(GrdIssueItem.Rows[Rowno].Cells[7].Value);
            ReqQty = Convert.ToDouble(GrdIssueItem.Rows[Rowno].Cells[5].Value);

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
                    GrdIssueItem.Rows[Rowno].Cells[7].Value = "0.00";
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
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                        ExpQty = IssueQty / Norms;
                        GrdIssueItem.Rows[i].Cells[9].Value = ExpQty;
                        GrdIssueItem.Rows[i].Cells[9].Value = Math.Round(ExpQty, 0).ToString();
                        Scrap = IssueQty - (ExpQty * FGWeight);
                        GrdIssueItem.Rows[i].Cells[10].Value = Scrap.ToString();
                    }
                    else
                    {
                        IssueQty = Convert.ToDouble(GrdIssueItem.Rows[i].Cells[7].Value);
                        ExpQty = IssueQty / Norms;
                        GrdIssueItem.Rows[i].Cells[9].Value = ExpQty;                       
                        Scrap = 0;
                        GrdIssueItem.Rows[i].Cells[10].Value = Scrap.ToString();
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

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }
                    StrAction = "Update";
                }

                if (SW.ValidateForm(this))
                {
                    //String StockValue;
                    //Double StockQty, IssueQty;
                    //StockQty = 0; IssueQty = 0;
                    //DataTable DtDataRe = new DataTable();
                    //for (int i = 0; i < GrdMatIssue.RowCount - 1; i++)
                    //{
                    //    StockQty = 0.00;
                    //    DtDataRe.Rows.Clear();
                    //    IssueQty = 0.00;
                    //    var newSort = from row in DtData1.AsEnumerable()
                    //                  where ((row.Field<string>("JobcardNo") == Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value))
                    //                  && (row.Field<string>("FGCode") == Convert.ToString(GrdMatIssue.Rows[i].Cells[1].Value))
                    //                  && (row.Field<string>("OperationCode") == Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value)))
                    //                  select row;
                    //    if (newSort.Any())
                    //    {
                    //        DtDataRe = newSort.CopyToDataTable();
                    //    }

                    //    for (int j = 0; j < DtDataRe.Rows.Count; j++)
                    //    {
                    //        IssueQty += Convert.ToDouble(DtDataRe.Rows[j]["IssueQty"]);
                    //    }

                    //        StockValue = SW.SWGet_SumQtyThree("ReqQty", "ViwReworkMatRequest", "JobcardNo", Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value), "FGCode", Convert.ToString(GrdMatIssue.Rows[i].Cells[1].Value), "OperationCode", Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value));
                    //    if (!string.IsNullOrEmpty(StockValue))
                    //    {
                    //        StockQty = Convert.ToDouble(StockValue);
                    //    }
                    //    if (StrAction == "Update")
                    //    {
                    //        StockValue = SW.SWGet_SumQtyThree("IssueQty", "Tbl_ReworkMatIssueDt1", "JobcardNo", Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value), "FGCode", Convert.ToString(GrdMatIssue.Rows[i].Cells[1].Value), "OperationCode", Convert.ToString(GrdMatIssue.Rows[i].Cells[3].Value));
                    //        if (!string.IsNullOrEmpty(StockValue))
                    //        {
                    //            StockQty += Convert.ToDouble(StockValue);
                    //        }
                    //    }
                    //    if (IssueQty > StockQty)
                    //    {
                    //        MessageBox.Show("issue qty should not greater than Request qty for Jobcard " + Convert.ToString(GrdMatIssue.Rows[i].Cells[0].Value), SW.strCompanyName);
                    //        return;
                    //    }
                    //}

                    if (SW.SWGridValidate(GrdMatIssue))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            if (ChkInnerStockQty() == false)
                            {
                                return;
                            }
                            ChangeRecord(StrAction);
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

                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialIssue");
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
                    if (GrdOperation.CurrentCell.ColumnIndex == 6)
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
                       
                        //txtReqAccyr.Text = spsreq[1];
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                        TxtReqNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["RequestNo"].Value);
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value));
                        DisplayInnerTable(Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "SelectInnSave");
                        TbMatIssue.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbMatIssue.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Stores", "Material Issue");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        //DataTable DtInc = new DataTable();
                        //DataTable DtMaxInc = new DataTable();

                        //DtInc = BL.MatIssSelect("IncNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", MdlAuto.StrAccYear, MdlAuto.SystemIP);
                        //DtMaxInc = BL.MatIssSelect("MaxIncNo", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", MdlAuto.StrAccYear, MdlAuto.SystemIP);

                        //if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        //{
                        //    string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        //    string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        //    if (VarInc != VarIncMax)
                        //    {
                        //        MessageBox.Show("Delete  allow only last entry", CompanyName);
                        //        return;

                        //    }
                        //}

                        //DataTable DTPrd = new DataTable();
                        //DataTable DtDC = new DataTable();

                        //DTPrd = BL.MatIssSelect("ProdOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);
                        //DtDC = BL.MatIssSelect("SCDCOut", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), "", "", "", "", "", "", MdlAuto.SystemIP);

                        //if (DTPrd.Rows.Count > 0 || DtDC.Rows.Count > 0)
                        //{
                        //    int VarPrd = Convert.ToInt16(DTPrd.Rows[0]["IncNo"]);
                        //    int VarDC = Convert.ToInt16(DtDC.Rows[0]["IncNo"]);

                        //    if (VarPrd > 0 || VarDC > 0)
                        //    {
                        //        MessageBox.Show("This Issue No Move To Another Transaction", CompanyName);
                        //        return;

                        //    }
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.ReworkMatIssueselect("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells["IssueNo"].Value), Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value), "", "", "", "");
                           
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show( DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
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
                        TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                FillGrid();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
            bool ChkInnerStockQty = true;
            DataTable DT = new DataTable();

            DataTable Dt = new DataTable();
            Dt = BL.DataTableCheck("ReworkMatReqCheckStock", StrAction, Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), DtData1);
            string TagValue = "False";
            bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("Flag").Equals(TagValue)).Count() > 0;
            if (exists)
            {
                ChkInnerStockQty = false;
                return false;
            }

            //DT = BL.MatIssInnerStock("InnerChkRework", Convert.ToString(TxtLocationCode.Text + TxtIssueNo.Text + "/" + TxtAccYear.Text), "", "", TxtLocationCode.Text, DtData1, DtData1);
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
            return ChkInnerStockQty;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
            //FillGrid();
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
                            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4); ;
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
            //FillGrid();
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
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReworkMaterialIssue");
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


        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdIssueItem_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
           
        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            double ReqQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[2].Value);
            double issueQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value);
            double StockQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[3].Value);
            if (ReqQty < issueQty)
            {
                issueQty = 0.00;
                GrdIssueItem.CurrentRow.Cells[4].Value = 0.00;
                MessageBox.Show("Issue quantity should not be greater than request quantity");
            }
            if (StockQty < issueQty)
            {
                GrdIssueItem.CurrentRow.Cells[4].Value = 0.00;
                MessageBox.Show("Issue quantity should not be greater than stock quantity");
            }
        }
        
    }
}
