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
    public partial class FrmStockOutward : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;

        DataTable DtData1, DtData2;
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow1;
        DataRow DRow2;
        Double OldQty = 0;

        public FrmStockOutward()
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

        private void FrmSubDc_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDespatch);
                SW.SWGridColor(GrdIssue);
                SW.SWGridColor(GrdOperation);
                SW.SWGridColor(GrdFillGrid);
                SW.SWRowHeaderNo(GrdFillGrid);
                TxtLocationCode.Focus();
                GrdDespatch.Enabled = true;
                SW.SWRowHeaderNo(GrdDespatch);
                SW.SWRowHeaderNo(GrdIssue);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWFormButtonStatus(this, "");
                SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData1 = new DataTable();
                DtData1.Columns.Add("OutwardNo", typeof(String));
                DtData1.Columns.Add("JobCardNo", typeof(String));
                DtData1.Columns.Add("ItemCode", typeof(String));
                DtData1.Columns.Add("GroupCode", typeof(String));
                DtData1.Columns.Add("IssueItemCode", typeof(String));
                DtData1.Columns.Add("IssueItemName", typeof(String));
                DtData1.Columns.Add("Norms", typeof(String));
                DtData1.Columns.Add("IssueType", typeof(String));
                DtData1.Columns.Add("JobPndQuantity", typeof(String));
                DtData1.Columns.Add("IssueQuantity", typeof(String));
                DtData1.Columns.Add("Uom", typeof(String));
                DtData1.Columns.Add("ExpectedQty", typeof(String));
                DtData1.Columns.Add("SINo", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                DtData1.Columns.Add("Scrap", typeof(String));
                DtData1.Columns.Add("Rate", typeof(String));
                DtData1.Columns.Add("Amount", typeof(String));

                DtData2 = new DataTable();
                DtData2.Columns.Add("OutwardNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("ItemCode", typeof(String));
                DtData2.Columns.Add("OperationCode", typeof(String));
                DtData2.Columns.Add("OperationName", typeof(String));
                DtData2.Columns.Add("Rate", typeof(String));
                DtData2.Columns.Add("SINO", typeof(int));
                DtData2.Columns.Add("RowNo", typeof(int));
                TxtDesMemoDate.Enabled = true;
                TxtDesMemoDate.ReadOnly = false;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                CmbProcessType.Text = "ST&Process";
                CodeGen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            DataSet DS = new DataSet();
            DS = BL.SelectStockOutwardDS(TxtSOutwardNo.Text, "Fill", TxtSLocCode.Text, TxtSSCCode.Text, TxtSJobCard.Text, SWOT_MFG.MdlAuto.StrAccYearNew, TxtFrom.Text, TxtTo.Text, "");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }
        }

        private void FillGrid1()
        {
            DataSet DS = new DataSet();
            DS = BL.SelectStockOutwardDS(TxtSOutwardNo.Text, "ShowFill", TxtSLocCode.Text, TxtSSCCode.Text, TxtSJobCard.Text, SWOT_MFG.MdlAuto.StrAccYearNew, TxtFrom.Text, TxtTo.Text, "");

            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS.Tables[0];
                GrdFillGrid.Refresh();
            }
        }

        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount;
            _Amount = 0;
            for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                _Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdIssue.Rows[i].Cells[9].Value = Convert.ToDouble(_Amount);
            }
        }

        private void FrmSubDc_KeyPress(object sender, KeyPressEventArgs e)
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
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_STOutwardHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtOutwardNo.Text =  Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtDesMemoDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtDesMemoDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    TxtDesMemoDate.ReadOnly = false;
                    TxtSubConCode.Focus();
                }
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_STOutwardHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtOutwardNo.Text =  Convert.ToString(String.Format("{0:D5}", _intIncNo));
                }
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

            String com = Convert.ToString(TxtLocationCode.Text + "" + TxtOutwardNo.Text + '/' + TxtAccYear.Text);
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("OutwardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("StockType", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("POQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("GRNNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("customerpartno", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["OutwardNo"] = Convert.ToString(com);
                DRow["StockType"] = Convert.ToString(GrdDespatch.Rows[i].Cells[0].Value);
                DRow["JobCardNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells[1].Value);
                DRow["ItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells[2].Value);
                DRow["ItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells[3].Value);
                DRow["customerpartno"] = Convert.ToString(GrdDespatch.Rows[i].Cells[4].Value);
                DRow["POQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GrdDespatch.Rows[i].Cells[6].Value);
                DRow["RetItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells[11].Value);
                DRow["RetItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells[12].Value);
                DRow["RetQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells[13].Value);
                DRow["Rate"] = Convert.ToString(GrdDespatch.Rows[i].Cells[17].Value);
                DRow["Amount"] = Convert.ToString(GrdDespatch.Rows[i].Cells[18].Value);
                DRow["Remarks"] = Convert.ToString(GrdDespatch.Rows[i].Cells[19].Value);
                DRow["GRNNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells[20].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;

            string ReworkVal = "";
            if (ChkRework.Checked == true)
            {
                ReworkVal = "1";
            }
            else
            {
                ReworkVal = "0";
            }

            DtInsert = BL.StockOutward(Convert.ToString(TxtLocationCode.Text + "" + TxtOutwardNo.Text + "/" + TxtAccYear.Text), TxtDesMemoDate.Text, TxtAccYear.Text, 
            Convert.ToInt16(TxtOutwardNo.Text), TxtSubConCode.Text, TxtSubConName.Text, TxtRefNo.Text, TxtRefDate.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1, DtAllocate2, TxtLocationCode.Text, ReworkVal, CmbProcessType.Text,
            TxtVehicle.Text, txtTotalAmount.Text, TxtRemarks.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Stock Outward No : " + Convert.ToInt16(TxtOutwardNo.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                GrdOperation.Rows.Clear();
                GrdIssue.Rows.Clear();
                GrdDespatch.Rows.Clear();
                //SW.SWCntrlsClear(this);

                string DcNo = Convert.ToString(TxtLocationCode.Text + "" + TxtOutwardNo.Text + "/" + TxtAccYear.Text);

                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
               
                if (CmbProcessType.Text == "ST")
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\STOutwardTrans.rpt", ("({Tbl_STOutwardHd.OutwardNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                else
                {
                    FrmRptView frmrep = new FrmRptView("Reports\\STOutward.rpt", ("({Tbl_STOutwardHd.OutwardNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }


                SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
                SW.SWCntrlsClear(this);

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbProcessType.Text = "ST&Process";
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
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
                    case "StockOutward":
                        if (string.IsNullOrEmpty(TxtSSCCode.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("select distinct A.OutwardNo,OutwardDate,BranchCode,BranchName from Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "StockOutward", "A.OutwardNo", "BranchCode", this, "where", "Outward No", "Branch Code", "Desc", "BranchName", "Branch Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSSCCode.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("select distinct A.OutwardNo,OutwardDate,BranchCode,BranchName from Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.BranchCode = '" + TxtSSCCode.Text + "' and A.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "StockOutward", "A.OutwardNo", "BranchCode", this, "where", "Despatch Memo No", "Branch Code", "Desc", "BranchName", "Branch Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSSCCode.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("select distinct A.OutwardNo,OutwardDate,BranchCode,BranchName from Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.BranchCode = '" + TxtSSCCode.Text + "' and B.JobCardNo = '" + TxtSJobCard.Text + "' and A.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "StockOutward", "A.OutwardNo", "BranchCode", this, "where", "Outward No", "Branch Code", "Desc", "BranchName", "Branch Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSSCCode.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("select distinct A.OutwardNo,OutwardDate,BranchCode,BranchName from Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and B.JobCardNo = '" + TxtSJobCard.Text + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ", "StockOutward", "A.OutwardNo", "BranchCode", this, "where", "Outward No", "Branch Code", "Desc", "BranchName", "Branch Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SubContractor":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,A.LocationName FROM  Tbl_Location A where  A.LocationCode <> '" + TxtLocationCode.Text + "'", "SubContractor", "A.LocationCode", "A.LocationName", this, "where", "Branch Code", "Branch Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCard":
                        if (CmbProcessType.Text == "ST")
                        {
                            if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) == "Part Stock")
                            {
                                SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,b.ItemName,a.Quantity,a.Uom,b.CustomerPartNo from Tbl_PartStock a,Tbl_ItemHd b,Tbl_FlowProcessDt c where a.ItemCode=c.RetItemCode and b.ItemCode=c.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                               // SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,b.ItemName,a.Quantity,a.Uom,b.CustomerPartNo from Tbl_PartStock a,Tbl_ItemHd b,Tbl_FlowProcessDt c where a.ItemCode=c.RetItemCode and b.ItemCode=c.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' and Status='Finished' ", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "b.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");

                            }
                            else if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) == "Final Stock")
                            {
                                SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,a.Quantity,a.Uom,a.CustomerPartNo from ViwFinalStockNew a where a.LocationCode='" + TxtLocationCode.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                            }
                            else if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) == "Item Stock")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.Quantity,a.UOM,a.CustomerPartNo from ViwItemStockNew a where a.LocationCode='" + TxtLocationCode.Text + "'", "JobCard", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.Quantity", "Quantity", "a.UOM", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            //SW.SWComSearch("select distinct a.JobCardNo,a.SubItemCode,a.ItemName,a.BOMQty,a.Uom,a.CustomerPartNo from ViwSTOutJobPnd a", "JobCard", "a.JobCardNo", "a.SubItemCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.BOMQty", "JobCard Qty", "a.Uom", "UOM", "a.CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                            SW.SWComSearch("select distinct a.JobCardNo,a.SubItemCode,a.ItemName,a.BOMQty,a.Uom,a.CustomerPartNo from ViwSTOutJobPnd a where a.LocationCode='" + TxtLocationCode.Text + "'", "JobCard", "a.JobCardNo", "a.SubItemCode", this, "where", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.BOMQty", "JobCard Qty", "a.Uom", "UOM", "a.CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        }
                        break;

                    case "IssueItem":
                        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                        {

                            SW.SWComSearch("select distinct A.ItemCode,B.ItemName,a.Uom,sum(a.Quantity) Quantity from Tbl_Partstock A,ViwItemAllDetails b where a.ItemCode=b.ItemCode and A.LocationCode='" + TxtLocationCode.Text + "' and A.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' group by  A.ItemCode,B.ItemName,a.Uom having sum(a.Quantity) > 0", "IssueItem", "A.ItemCode", "B.ItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Desc", "a.Uom", "Uom", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                           // SW.SWComSearch(" select * from (  select distinct A.ItemCode,B.MaterialName ItemName,a.Uom,sum(a.Quantity) Quantity from Tbl_Partstock A,tbl_bomdt b where a.ItemCode=b.MaterialCode and a.Quantity>0  and A.LocationCode='" + TxtLocationCode.Text + "' and b.PartCode= '" + Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) + "' group by  A.ItemCode,B.MaterialName ,a.Uom  ) as a  ", "IssueItem", "A.ItemCode", "B.ItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Desc", "a.Uom", "Uom", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                            
                        }
                        else
                        {
                            SW.SWComSearch("select a.ItemCode,a.ItemName,a.Uom,a.Quantity from(select a.ItemCode,b.ItemName,a.Uom,SUM(a.IssueQty) as Quantity from Tbl_ItemIssueStock a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.IssueQty>0 and a.LocationCode='" + TxtLocationCode.Text + "' and a.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and a.FGItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) + "' group by a.ItemCode,b.ItemName,a.Uom) as a", "IssueItem", "a.ItemCode", "a.ItemName", this, "", "Item Code", "Item Name", "Desc", "a.Uom", "Uom", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Operation":
                        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                        {
                            String IssueCode = Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value);
                            int OpNo = Convert.ToInt16(SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", IssueCode));
                            SW.SWComSearch("select a.OpCode,b.OperationName from Tbl_FlowProcessDt a,Tbl_Operation b where a.OpCode=b.OperationCode and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) + "' and OpNo>"+OpNo+"", "Operation", "a.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "OpNo", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select a.OpCode,b.OperationName from Tbl_FlowProcessDt a,Tbl_Operation b where a.OpCode=b.OperationCode and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) + "'", "Operation", "a.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "OpNo", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct LocationCode ,LocationName from Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.Qty,a.UOM,b.CustomerPartNo from  ViwSCDCPnd a  left join Tbl_ItemHd b on a.ItemCode=b.ItemCode where LocationCode='" + TxtLocationCode.Text + "' and   PONo='" + TxtRefNo.Text + "'", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Qty", "Qty", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        break;

                    case "SSCName":
                        if (string.IsNullOrEmpty(TxtSOutwardNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.BranchCode,A.BranchName FROM Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.BranchCode", "A.BranchName", this, "where", "Branch Code", "Branch Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSOutwardNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.BranchCode,A.BranchName FROM Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.OutwardNo = '" + TxtSOutwardNo.Text + "' and B.JobCardNo = '" + TxtSJobCard.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.BranchCode", "A.BranchName", this, "where", "Branch Code", "Branch Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSOutwardNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.BranchCode,A.BranchName FROM Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and A.OutwardNo = '" + TxtSOutwardNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.BranchCode", "A.BranchName", this, "where", "Branch Code", "Branch Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSOutwardNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.BranchCode,A.BranchName FROM Tbl_STOutwardHd A,Tbl_STOutwardDt B where A.OutwardNo = B.OutwardNo and B.JobCardNo = '" + TxtSJobCard.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.BranchCode", "A.BranchName", this, "where", "Branch Code", "Branch Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SLocation":
                        SW.SWComSearch("SELECT DISTINCT A.LocationCode,B.LocationName FROM Tbl_STOutwardHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobCard":
                        if (string.IsNullOrEmpty(TxtSOutwardNo.Text) && string.IsNullOrEmpty(TxtSSCCode.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_STOutwardHd A inner join Tbl_STOutwardDt B on  A.OutwardNo = B.OutwardNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSOutwardNo.Text) && !string.IsNullOrEmpty(TxtSSCCode.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_STOutwardHd A inner join Tbl_STOutwardDt B on  A.OutwardNo = B.OutwardNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode where A.BranchCode = '" + TxtSSCCode.Text + "' and A.OutwardNo = '" + TxtSOutwardNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSOutwardNo.Text) && string.IsNullOrEmpty(TxtSSCCode.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_STOutwardHd A inner join Tbl_STOutwardDt B on  A.OutwardNo = B.OutwardNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where A.OutwardNo = '" + TxtSOutwardNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSOutwardNo.Text) && !string.IsNullOrEmpty(TxtSSCCode.Text))
                        {
                            SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_STOutwardHd A inner join Tbl_STOutwardDt B on  A.OutwardNo = B.OutwardNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where A.BranchCode = '" + TxtSSCCode.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.OutwardDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Desc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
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
                    case "StockOutward":
                        TxtSOutwardNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtSubConCode.Focus();
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SSCName":
                        TxtSSCCode.Text = FrmView.listvar;
                        TxtSSCName.Text = FrmView.ListSubVar;
                        break;

                    case "SJobCard":
                        TxtSJobCard.Text = FrmView.listvar;
                        break;

                    case "SubContractor":
                        TxtSubConCode.Text = FrmView.listvar;
                        TxtSubConName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        int RowCount = GrdDespatch.RowCount;
                        if (CmbProcessType.Text == "ST")
                        {
                            if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) == "Item Stock")
                            {
                                if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                                {
                                    if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 2))
                                    {
                                        RowCount = GrdDespatch.RowCount;
                                        GrdDespatch.Rows.Add();
                                        //GrdDespatch.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                        GrdDespatch.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                        GrdDespatch.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                        GrdDespatch.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                        GrdDespatch.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                        GrdDespatch.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar2;
                                        GrdDespatch.Rows[RowCount - 1].Cells[5].Selected = true;
                                        GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells[5];

                                        DataSet DS = new DataSet();
                                       // DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text,"GRNNo","", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                        //if (DS.Tables[0].Rows.Count > 0)
                                        //{
                                        //    GrdDespatch.Rows[RowCount - 1].Cells[20].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                        //}


                                    }
                                    else
                                    {
                                        MessageBox.Show("Item Already Exists", SW.strCompanyName);
                                    }
                                }
                                else
                                {

                                    if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 2))
                                    {
                                        //GrdDespatch.CurrentRow.Cells[1].Value = FrmView.listvar;
                                        GrdDespatch.CurrentRow.Cells[2].Value = FrmView.listvar;
                                        GrdDespatch.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                        GrdDespatch.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                                        GrdDespatch.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                                        GrdDespatch.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                        GrdDespatch.CurrentRow.Cells[5].Selected = true;
                                        GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells[5];

                                        DataSet DS = new DataSet();
                                       // DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text, "GRNNo", "", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                        //if (DS.Tables[0].Rows.Count > 0)
                                        //{
                                        //    GrdDespatch.CurrentRow.Cells[20].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                        //}
                                    }
                                    else
                                    {
                                        MessageBox.Show("Item Already Exists", SW.strCompanyName);
                                    }
                                }
                            }
                            else
                            {
                                if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                                {
                                    if (SW.SWGridCheckReaptedTwo(GrdDespatch, FrmView.listvar, FrmView.ListSubVar, 1, 2))
                                    {
                                        RowCount = GrdDespatch.RowCount;
                                        GrdDespatch.Rows.Add();
                                        GrdDespatch.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                        GrdDespatch.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                        GrdDespatch.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                        GrdDespatch.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar4;
                                        GrdDespatch.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                        GrdDespatch.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                        GrdDespatch.Rows[RowCount - 1].Cells[5].Selected = true;
                                        GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells[5];

                                        DataSet DS = new DataSet();
                                     //   DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text, "GRNNo", "", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                        //if (DS.Tables[0].Rows.Count > 0)
                                        //{
                                        //    GrdDespatch.Rows[RowCount - 1].Cells[20].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                        //}
                                    }
                                    else
                                    {
                                        MessageBox.Show("JobCard & Item Already Exists", SW.strCompanyName);
                                    }
                                }
                                else
                                {
                                    if (SW.SWGridCheckReaptedTwo(GrdDespatch, FrmView.listvar, FrmView.ListSubVar, 1, 2))
                                    {
                                        GrdDespatch.CurrentRow.Cells[1].Value = FrmView.listvar;
                                        GrdDespatch.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                        GrdDespatch.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                        GrdDespatch.CurrentRow.Cells[4].Value = FrmView.ListSubVar4;
                                        GrdDespatch.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                        GrdDespatch.CurrentRow.Cells[6].Value = FrmView.ListSubVar3;
                                        GrdDespatch.CurrentRow.Cells[5].Selected = true;
                                        GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells[5];

                                        DataSet DS = new DataSet();
                                      //  DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text, "GRNNo", "", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                        //if (DS.Tables[0].Rows.Count > 0)
                                        //{
                                        //    GrdDespatch.CurrentRow.Cells[20].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                        //}
                                    }
                                    else
                                    {
                                        MessageBox.Show("JobCard & Item Already Exists", SW.strCompanyName);
                                    }
                                }
                            }
                        }
                        else
                        {
                            if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 1))
                                {
                                    RowCount = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                    GrdDespatch.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDespatch.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar4;
                                    GrdDespatch.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                    GrdDespatch.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                    GrdDespatch.Rows[RowCount - 1].Cells[9].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells[9];

                                    DataSet DS = new DataSet();
                                  //  DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text, "GRNNo", "", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                    //if (DS.Tables[0].Rows.Count > 0)
                                    //{
                                    //    GrdDespatch.Rows[RowCount - 1].Cells[18].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                    //}
                                }
                                else
                                {
                                    MessageBox.Show("JobCard No Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 1))
                                {
                                    GrdDespatch.CurrentRow.Cells[1].Value = FrmView.listvar;
                                    GrdDespatch.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                    GrdDespatch.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                    GrdDespatch.CurrentRow.Cells[4].Value = FrmView.ListSubVar4;
                                    GrdDespatch.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                    GrdDespatch.CurrentRow.Cells[6].Value = FrmView.ListSubVar3;
                                    GrdDespatch.CurrentRow.Cells[9].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells[9];

                                    DataSet DS = new DataSet();
                                   // DS = BL.SelectStockOutwardDS(TxtOutwardNo.Text, "GRNNo", "", FrmView.ListSubVar, FrmView.listvar, "", "", "", "");
                                    if (DS.Tables[0].Rows.Count > 0)
                                    {
                                        GrdDespatch.CurrentRow.Cells[18].Value = DS.Tables[0].Rows[0][0].ToString().Substring(1);
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("JobCard Already Exists", SW.strCompanyName);
                                }
                            }
                        }
                        break;

                    case "Item":
                        RowCount = GrdDespatch.RowCount;
                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 2))
                            {
                                RowCount = GrdDespatch.RowCount;
                                GrdDespatch.Rows.Add();
                                GrdDespatch.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdDespatch.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GrdDespatch.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells[11].Value = FrmView.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells[12].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells[8].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "RetItem":
                        if (!String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value)) || !String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value)))
                        {
                            if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 9))
                            {
                                GrdDespatch.CurrentRow.Cells[11].Value = FrmView.listvar;
                                GrdDespatch.CurrentRow.Cells[12].Value = FrmView.ListSubVar;
                                GrdDespatch.CurrentRow.Cells[13].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells[13];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "IssueItem":
                        String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
                        String[] sps1;
                        sps1 = sp1.Split("-".ToCharArray());
                        //if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                        //{
                        Double OpNo = 0;
                        OpNo = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", sp1, "RetItemCode", FrmView.listvar, "", ""));
                        RowCount = GrdIssue.RowCount;
                        if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                            {
                                RowCount = GrdIssue.RowCount;
                                GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                // GrdIssue.Rows[RowCount - 1].Cells[3].Value = "1";
                                GrdIssue.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GrdIssue.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                                GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                            {
                                GrdIssue.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdIssue.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                //GrdIssue.CurrentRow.Cells[3].Value = "1";
                                GrdIssue.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                GrdIssue.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GrdIssue.CurrentRow.Cells[6].Selected = true;
                                GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                            }
                        }
                        //}
                        break;

                    case "Operation":
                        RowCount = GrdOperation.RowCount;
                        if ((GrdOperation.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdOperation, FrmView.listvar, 0))
                            {
                                RowCount = GrdOperation.RowCount;
                                GrdOperation.Rows.Add();
                                GrdOperation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdOperation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdOperation.Rows[RowCount - 1].Cells[2].Value = "0.00";
                                GrdOperation.Rows[RowCount].Cells[2].Selected = true;
                                GrdOperation.CurrentCell = GrdOperation.Rows[RowCount].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdOperation, FrmView.listvar, 0))
                            {
                                GrdOperation.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdOperation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdOperation.CurrentRow.Cells[2].Value = "0.00";
                                GrdOperation.CurrentRow.Cells[2].Selected = true;
                                GrdOperation.CurrentCell = GrdOperation.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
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

        public void DisplayHeaderTable(String OutwardNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value);
                DS = BL.SelectStockOutwardDS(OutwardNo, "SelectHD", "", "", "", "", "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = po.Split('/');
                    ChkRework.Enabled = false;
                    TxtOutwardNo.Text = no[0].Substring(no[0].Length - 5, 5);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Reworks"]) == "1")
                    {
                        ChkRework.Checked = true;
                    }
                    else
                    {
                        ChkRework.Checked = false;
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[0]["OutwardDate"]) == "")
                    {
                        TxtDesMemoDate.Text = "";
                    }
                    else
                    {
                        TxtDesMemoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["OutwardDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtSubConCode.Text = DS.Tables[0].Rows[0]["BranchCode"].ToString();
                    TxtSubConName.Text = DS.Tables[0].Rows[0]["BranchName"].ToString();
                    TxtRefNo.Text = DS.Tables[0].Rows[0]["ReferenceNo"].ToString();
                    TxtVehicle.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ReferenceDate"]) == "")
                    {
                        TxtRefDate.Text = "";
                    }
                    else
                    {
                        TxtRefDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ReferenceDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    txtTotalAmount.Text = DS.Tables[0].Rows[0]["totalamount"].ToString();
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    if (DS.Tables[0].Rows[0]["Reworks"].ToString() == "0")
                    {
                        ChkRework.Checked = true;
                    }
                    else
                    {
                        ChkRework.Checked = false;
                    }
                    CmbProcessType.Text = DS.Tables[0].Rows[0]["ProcessType"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String OutwardNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectStockOutwardDS(OutwardNo, "SelectDt", "", "", "", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdDespatch.Rows.Add();
                        GrdDespatch.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["StockType"].ToString();
                        GrdDespatch.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdDespatch.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdDespatch.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["POQuantity"].ToString();
                        GrdDespatch.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                        GrdDespatch.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdDespatch.Rows[i].Cells[12].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["RetItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["RetQuantity"].ToString();
                        GrdDespatch.Rows[i].Cells[17].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdDespatch.Rows[i].Cells[18].Value = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdDespatch.Rows[i].Cells[19].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdDespatch.Rows[i].Cells[20].Value = DS.Tables[0].Rows[i]["GRNNo"].ToString();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayIssueTable(String OutwardNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.SelectStockOutward(OutwardNo, Type, "", "", "", "", "", "", "");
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

        public void DisplayOperationTable(String OutwardNo, String Type)
        {
            try
            {
                try
                {
                    DtData2 = BL.SelectStockOutward(OutwardNo, Type, "", "", "", "", "", "", "");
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

        private void TxtDesMemoDate_Enter(object sender, EventArgs e)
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

        private void TxtDesMemoDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDesMemoDate);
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

        private void TxtDesMemoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDesMemoDate.Text != "")
                {
                    if (TxtDesMemoDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDesMemoDate.Text);
                        TxtDesMemoDate.Clear();
                        TxtDesMemoDate.Focus();
                    }
                }
                if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    MessageBox.Show("DC Date Should be Within the Accounting Year");
                    TxtDesMemoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Please select the Location", SW.strCompanyName);
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS3, label6, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("SubContractor");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select the Location", SW.strCompanyName);
                            return;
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

        private void TxtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please select the Location", SW.strCompanyName);
                        return;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label6.Visible = false;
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDesMemoDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtRefDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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

        private void GrdDespatch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 9)
                    {
                        MainVisibleStatus("Disable");
                        TxtIssJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[1].Value);
                        TxtIssPartCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[2].Value);
                        TxtIssPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[3].Value);
                        txtDcQty.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[5].Value);
                        GrdIssue.Focus();

                        string ItemType = SW.SWGet_Name("ItemType", "Tbl_JobCard", "JobCardNo", Convert.ToString(TxtIssJobCardNo.Text));

                        //if (DtData1.Rows.Count >= 1)
                        //{
                        //    FillInnerGridIssue(DtData1, "DtData1");
                        //}

                        if (ChkInnerData(DtData1, "DtData1", TxtIssPartCode.Text, TxtIssJobCardNo.Text) == true)
                        {
                            FillInnerGridIssue(DtData1, "DtData1");
                        }
                        //else
                        //{
                        //    if (ItemType == "Material")
                        //    {
                        //        DataSet DS = new DataSet();
                        //        GrdIssue.Rows.Clear();
                        //        DS = BL.SelectStockOutwardDS("", "JCItemPending", TxtLocationCode.Text, "", TxtIssJobCardNo.Text, "", "", "","");
                        //        int row = DS.Tables[0].Rows.Count;
                        //        if (row > 0)
                        //        {
                        //            for (int i = 0; i < row; i++)
                        //            {
                        //                GrdIssue.Rows.Add();
                        //                GrdIssue.Rows[i].Cells[0].Value = "Material";
                        //                GrdIssue.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        //                GrdIssue.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        //                GrdIssue.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Norms"].ToString();
                        //                GrdIssue.Rows[i].Cells[4].Value = "";
                        //                GrdIssue.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PendingQty"].ToString();
                        //                GrdIssue.Rows[i].Cells[5].ReadOnly = true;
                        //                GrdIssue.Rows[i].Cells[6].Value = "0";
                        //                GrdIssue.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        //            }
                        //        }
                        //        DataTable Dt2 = BL.SelectStockOutward(TxtSubConCode.Text, "DCPedningDetails", TxtLocationCode.Text, TxtIssPartCode.Text, TxtIssJobCardNo.Text, "", "", "","");
                        //        if (Dt2.Rows.Count > 0)
                        //        {
                        //            PopUp PP = new PopUp();
                        //            PP.Data(Dt2, this, "Subcontractor DC");
                        //            PP.Text = "Previous JobCard Pending Details";
                        //            PP.ShowDialog();
                        //        }
                        //    }
                        //}
                        //GrpBoxIss.Left = (this.Width / 2) - (GrpBoxIss.Width / 2);
                        //GrpBoxIss.Top = (this.Height / 3) - (GrpBoxIss.Height / 3);

                        MainVisibleStatus("Disable");
                        GrpBoxIss.Visible = true;
                        GrpBoxIss.BringToFront();
                        GrpBoxOp.Visible = false;
                        LblDelRow.Visible = false;
                    }

                    else if (GrdDespatch.CurrentCell.ColumnIndex == 10)
                    {
                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value) != "")
                        {
                            MainVisibleStatus("Disable");
                            TxtOpJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[1].Value);
                            TxtOpPartNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[2].Value);
                            TxtOpPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells[3].Value);

                            GrpBoxOp.Left = (this.Width / 2) - (GrpBoxOp.Width / 2);
                            GrpBoxOp.Top = (this.Height / 3) - (GrpBoxOp.Height / 3);

                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGridOp(DtData2, "DtData2");
                            }

                            MainVisibleStatus("Disable");
                            GrpBoxOp.Visible = true;
                            GrpBoxOp.BringToFront();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbProcessType.Text == "ST")
                {
                    if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) != "Item Stock")
                    {
                        if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
                        }
                    }
                }
                else
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbProcessType.Text == "ST")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 5 || GrdDespatch.CurrentCell.ColumnIndex == 6)
                    {
                        ChkStockQtyNew();
                    }

                    if (GrdDespatch.CurrentCell.ColumnIndex >= 17)  //if (GrdDespatch.CurrentCell.ColumnIndex == 17)
                    {
                        CalcAmount();
                    }
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1 || GrdDespatch.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDespatch_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbProcessType.Text == "ST")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 5 || GrdDespatch.CurrentCell.ColumnIndex == 6)
                    {
                        ChkStockQtyNew();
                    }
                    //if (GrdDespatch.CurrentCell.ColumnIndex >= 17)  //if (GrdDespatch.CurrentCell.ColumnIndex == 17)
                    //{
                    //    CalcAmount();
                    //}

                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1 || GrdDespatch.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp2.Visible = false;
                }
                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CalcAmount()
        {
            Double _Qty, _Rate, _Amount,_TotalAmount,_Amount1;
            _Amount = 0; _Amount1 = 0;

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdDespatch.Rows[i].Cells[5].Value);
                _Rate = Convert.ToDouble(GrdDespatch.Rows[i].Cells[17].Value);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                GrdDespatch.Rows[i].Cells[18].Value = Convert.ToDouble(_Amount);
                _Amount1 = _Amount1 +Convert.ToDouble( _Amount);

                  txtTotalAmount.Text = _Amount1.ToString("0.00");
            }
        }

        private void GrdDespatch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDespatch, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (CmbProcessType.Text == "ST")
                    {
                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) != "Item Stock")
                        {
                            if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                            {
                                Callsearch("JobCard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            if (GrdDespatch.CurrentCell.ColumnIndex == 2)
                            {
                                Callsearch("JobCard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else if (CmbProcessType.Text == "ST&Process")
                    {
                        if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdDespatch.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String JobCardNo, PartCode;
                            JobCardNo = Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value);
                            PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
                            SW.STRowDeleteNew(GrdDespatch);
                            InnerDataDelF2Outer(DtData1, JobCardNo, PartCode);
                            InnerDataDelF2Outer(DtData2, JobCardNo, PartCode);
                        }
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDespatch.Rows.Insert(GrdDespatch.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                //{
                if (GrdIssue.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                    FrmV.Show(this);
                }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdIssue_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal();
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 ||  GrdIssue.CurrentCell.ColumnIndex == 9)
                {
                    GrdIssue.CurrentRow.Cells[6].ReadOnly = false;
                    ChkStockQty();
                    CalExpQty();
                    ChkPendingQty();
                }
                if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdIssue.CurrentCell.ColumnIndex == 1)
                    {
                        LblInnHelp1.Visible = true;
                    }
                }
                if (GrdIssue.RowCount > 1)
                {
                    LblInnRowDel1.Visible = true;
                }
                else
                {
                    LblInnRowDel1.Visible = false;
                }              
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
                {
                    ChkStockQty();
                    CalExpQty();
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal();
                if (GrdIssue.CurrentCell.ColumnIndex == 1)
                {
                    LblInnHelp1.Visible = false;
                }
                if (GrdIssue.RowCount > 1)
                {
                    LblInnRowDel1.Visible = true;
                }
                else
                {
                    LblInnRowDel1.Visible = false;
                }
                if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
                {
                    ChkStockQty();
                    ChkPendingQty();
                    CalExpQty();
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdIssue, 1, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
                    {
                        if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
                        {
                            ChkStockQty();
                            CalExpQty();
                        }
                        if (GrdIssue.CurrentCell.ColumnIndex == 1)
                        {
                            //if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                            //{
                            Callsearch("IssueItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
                            //}
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, IssueCode;
                    JobCardNo = TxtIssJobCardNo.Text;
                    PartCode = TxtIssPartCode.Text;
                    IssueCode = Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value);
                    SW.STRowDelete(GrdIssue);
                    InnerDataDelF2(DtData1, JobCardNo, PartCode, IssueCode);
                }
                SW.SWRowHeaderNo(GrdIssue);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GrdOperation_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdOperation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    LblInnHelp2.Visible = true;
                }
                if (GrdOperation.RowCount > 1)
                {
                    LblInnRowDel2.Visible = true;
                }
                else
                {
                    LblInnRowDel2.Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdOperation_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOperation.CurrentCell.ColumnIndex == 0)
                {
                    LblInnHelp2.Visible = false;
                }
                if (GrdOperation.RowCount > 1)
                {
                    LblInnRowDel2.Visible = true;
                }
                else
                {
                    LblInnRowDel2.Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdOperation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdOperation, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, PartCode, OpCode;
                    JobCardNo = TxtOpJobCardNo.Text;
                    PartCode = TxtOpPartNo.Text;
                    OpCode = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdOperation);
                    InnerDataOpDelF2(DtData2, JobCardNo, PartCode, OpCode);
                }
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtIssJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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
     
        private void TxtIssPartCode_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void TxtIssPartName_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtOpJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtOpPartCode_KeyPress(object sender, KeyPressEventArgs e)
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
      
        private void TxtOpPartName_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void FillInnerGridIssue(DataTable DataTab, String st)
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
                        int intr = 0;
                        intr = 0;
                        GrdIssue.Rows.Clear();
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["OutwardNo"].ToString() == (TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text)) && (DtData1.Rows[inti]["ItemCode"].ToString() == TxtIssPartCode.Text) && (DtData1.Rows[inti]["JobCardNo"].ToString() == TxtIssJobCardNo.Text))
                            {
                                GrdIssue.Rows.Add();
                                GrdIssue.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                GrdIssue.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["IssueItemCode"].ToString();
                                GrdIssue.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueItemName"].ToString();
                                GrdIssue.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Norms"].ToString();
                                GrdIssue.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueType"].ToString();
                                GrdIssue.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["JobPndQuantity"].ToString();
                                GrdIssue.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["IssueQuantity"].ToString();
                                GrdIssue.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GrdIssue.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Rate"].ToString();
                                GrdIssue.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
                                GrdIssue.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ExpectedQty"].ToString();
                                GrdIssue.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Scrap"].ToString();
                                intr += 1;
                            }
                    
                        }

                        if (GrdIssue.Rows.Count==1)
                        {
                            GrdIssue.Rows.Add();
                            GrdIssue.CurrentRow.Cells[1].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
                            GrdIssue.CurrentRow.Cells[2].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells[3].Value);
                            GrdIssue.CurrentRow.Cells[7].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells[6].Value);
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
                String OutwardNo = Convert.ToString(TxtLocationCode.Text+TxtOutwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtIssJobCardNo.Text;
                        String PartCode = TxtIssPartCode.Text;

                        if ((DtData1.Rows[j - 1]["OutwardNo"].ToString() == OutwardNo &&  DtData1.Rows[j-1]["JobCardNo"].ToString()==TxtIssJobCardNo.Text &&  DtData1.Rows[j - 1]["ItemCode"].ToString() == PartCode))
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


        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdDespatch.CurrentRow.Cells[6].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdIssue.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["OutwardNo"].ToString() == TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

    


        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String PartCode, String IssueCode)
        {
            try
            {
                String VntOutwardNo = Convert.ToString(TxtLocationCode.Text+TxtOutwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)) && (DtData1.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData1.Rows[j - 1][3].ToString() == IssueCode)))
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
      
        private void FillInnerGridOp(DataTable DataTab2, String st)
        {
            try
            {
                if (Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) != String.Empty)
                {
                   String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData2")
                    {
                        GrdOperation.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["OutwardNo"].ToString() ==TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData2.Rows[inti]["ItemCode"].ToString() == TxtOpPartNo.Text) && (DtData2.Rows[inti]["JobCardNo"].ToString() == TxtOpJobCardNo.Text))
                            {
                                GrdOperation.Rows.Add();
                                GrdOperation.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["OperationCode"].ToString();
                                GrdOperation.Rows[intr].Cells[1].Value = DataTab2.Rows[inti]["OperationName"].ToString();
                                GrdOperation.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["Rate"].ToString();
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
        
        private void InnerDataOpDel(DataTable DT2)
        {
            try
            {
                String OutwardNo = Convert.ToString(TxtLocationCode.Text+TxtOutwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = TxtOpJobCardNo.Text;
                        String PartCode = TxtOpPartNo.Text;

                        if ((DtData2.Rows[j - 1][0].ToString() == OutwardNo & DtData2.Rows[j - 1][1].ToString() == JobCardNo & DtData2.Rows[j - 1][2].ToString() == PartCode))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
       
        private void InnerDataOpDelF2(DataTable DT2, String JobCardNo, String PartCode, String OpCode)
        {
            try
            {
                String VntOutwardNo = Convert.ToString(TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)) && (DtData2.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData2.Rows[j - 1][3].ToString() == OpCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void ChkStockQty()
        {
            String JobCardNo, MatCode, Type, PartNo, ReqType = "";
            Double IssQty, StkQty, SfItemStk;
            StkQty = 0;
            IssQty = 0;

            DataTable DtItemStock = new DataTable();
            DataTable DtOldStock = new DataTable();

            for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
                {
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    PartNo = TxtIssPartCode.Text;
                    //JobCardNo = Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value);
                    //PartNo = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                    ReqType = SW.SWGet_Name("ReqFor", "Tbl_MatReqDt", "JobCardNo", JobCardNo);
                    
                    if (ReqType == "InHouse")
                    {
                        DtItemStock = BL.SelectStockOutward("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                    }
                    else if (ReqType == "Both")
                    {
                        DtItemStock = BL.SelectStockOutward("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                    }
                    else
                    {
                        DtItemStock = BL.SelectStockOutward("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                    }

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    DtOldStock = BL.SelectStockOutward(TxtLocationCode.Text + "" + TxtOutwardNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", "");
                    if (DtOldStock.Rows.Count > 0)
                    {
                        OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                    }

                    if (IssQty > (StkQty + OldQty))
                    {
                        MessageBox.Show("Available Stock Qty is ::" + (StkQty + OldQty), SW.strCompanyName);
                        GrdIssue.Rows[i].Cells[6].Value = "0.0";
                    }
                }

                else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                {
                    StkQty = 0;
                    IssQty = 0;
                    SfItemStk = 0;
                    Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                    JobCardNo = TxtIssJobCardNo.Text;
                    //JobCardNo = Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value);
                    MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

                    string OPNo = SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", MatCode);
                    string SFType = SW.SWGet_Name("SFToComponent", "Tbl_JobCard", "JobCardNo", JobCardNo);

                    if (SFType == "1" && OPNo == "10")
                    {
                        DtItemStock = BL.SelectStockOutward("", "ItemPartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                        if (DtItemStock.Rows.Count > 0)
                        {
                            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                        }
                    }
                    else
                    {
                        DtItemStock = BL.SelectStockOutward("", "PartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                        if (DtItemStock.Rows.Count > 0)
                        {
                            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                        }

                        /* Send  Supplier Purchase SfemiFinished Item Based*/
                        DtItemStock = BL.SelectStockOutward("", "ItemPartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", "");
                        if (DtItemStock.Rows.Count > 0)
                        {
                            SfItemStk = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                        }
                    }

                    DtOldStock = BL.SelectStockOutward(TxtLocationCode.Text + "" + TxtOutwardNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", "");
                    if (DtOldStock.Rows.Count > 0)
                    {
                        OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
                    }

                    if (IssQty > (StkQty + SfItemStk + OldQty))
                    {
                        MessageBox.Show("Available Stock Qty is ::" + (StkQty + SfItemStk + OldQty), SW.strCompanyName);
                        GrdIssue.Rows[i].Cells[6].Value = "0.0";
                    }
                }
            }
        }

        private bool ChkStockQtyNew()
        {
            bool chk = true;
            String JobCardNo, ItemCode;
            Double IssQty, StkQty;
            StkQty = 0; IssQty = 0;

            DataTable DtItemStock = new DataTable();

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdDespatch.Rows[i].Cells[0].Value) == "Item Stock")
                {
                    JobCardNo = Convert.ToString(GrdDespatch.Rows[i].Cells[1].Value);
                    ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells[2].Value);
                    IssQty = Convert.ToDouble(GrdDespatch.Rows[i].Cells[5].Value);

                    DtItemStock = BL.SelectStockOutward("", "ItemStock", TxtLocationCode.Text, ItemCode, "", "", "", "", "");

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    if (IssQty > StkQty)
                    {
                        MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                        GrdDespatch.Rows[i].Cells[5].Value = "0.0";
                    }
                }

                else if (Convert.ToString(GrdDespatch.Rows[i].Cells[0].Value) == "Part Stock")
                {
                    JobCardNo = Convert.ToString(GrdDespatch.Rows[i].Cells[1].Value);
                    ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells[2].Value);
                    IssQty = Convert.ToDouble(GrdDespatch.Rows[i].Cells[5].Value);

                    DtItemStock = BL.SelectStockOutward("", "PartStock", TxtLocationCode.Text, ItemCode, JobCardNo, "", "", "", "");

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    if (IssQty > StkQty)
                    {
                        MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                        GrdDespatch.Rows[i].Cells[5].Value = "0.0";
                    }
                }

                else
                {
                    JobCardNo = Convert.ToString(GrdDespatch.Rows[i].Cells[1].Value);
                    ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells[2].Value);
                    IssQty = Convert.ToDouble(GrdDespatch.Rows[i].Cells[5].Value);

                    DtItemStock = BL.SelectStockOutward("", "FinalStock", TxtLocationCode.Text, ItemCode, JobCardNo, "", "", "", "");

                    if (DtItemStock.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
                    }

                    if (IssQty > StkQty)
                    {
                        MessageBox.Show("Available Stock Qty is ::" + (StkQty), SW.strCompanyName);
                        GrdDespatch.Rows[i].Cells[5].Value = "0.0";
                       // return;
                        chk = false;
                        return chk;
                        
                    }
                }
            }

            return chk;
        }

        //private void CalExpQty()
        //{
        //    Double IssQty = 0.0000, Norms = 0.0000,  ExpQty=0.0000,Rate=0;
        //    for (int i = 0; i < GrdIssue.RowCount - 1; i++)
        //    {
        //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
        //        //Norms = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
        //        Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);

        //        GrdIssue.Rows[i].Cells[9].Value = IssQty * Rate;
        //        String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
        //        String[] sps1;
        //        sps1 = sp1.Split("-".ToCharArray());
        //        GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();

        //        // FGWeight = Convert.ToDouble(SW.SWGetTblFld("FcWeight", "viwBOMApprovals", "FgCode", sps1[0], "GrdItemCode", Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), "", ""));

        //        if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
        //        {
        //            GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();
        //        }
        //        else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
        //        {
        //            String MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
        //            String GroupCode = SW.SWGet_Name("MainGroup", "ViwItemApprovals", "ItemCode", MatCode);
        //            Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMDt", "PartCode", TxtIssPartCode.Text, "MaterialCode", MatCode, "", ""));
        //            ExpQty = Math.Round(IssQty / Norms, 0);
        //            GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
        //        }
        //    }
        //}

        private void CalExpQty()
        {
            if (GrdIssue.CurrentRow == null) return;

            int i = GrdIssue.CurrentRow.Index;

            double IssQty = 0;
            double Norms = 0;
            double ExpQty = 0;
            double Rate = 0;

            IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);

            GrdIssue.Rows[i].Cells[9].Value = IssQty * Rate;

            if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
            {
                GrdIssue.Rows[i].Cells[10].Value = IssQty;
            }
            else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
            {
                string MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                String GroupCode = SW.SWGet_Name("MainGroup", "ViwItemApprovals", "ItemCode", MatCode);
                Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMDt", "PartCode", TxtIssPartCode.Text, "MaterialCode", MatCode, "", ""));
                ExpQty = Math.Round(IssQty / Norms, 0);
                GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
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

        private void TxtIssJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtIssPartCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtIssPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpPartCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void InnerDataDelF2Outer(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                String VntOutwardNo = Convert.ToString(TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if(DT1==DtData1)
                        {
                            if ((DtData1.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                        }
                        else if (DT1 == DtData2)
                        {
                            if ((DtData2.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntOutwardNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
      
        private void GrdDespatch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssue);
            }
            catch (Exception ex)
            {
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

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSubDc_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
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
                if (TxtSubConCode.Text == "")
                {
                    MessageBox.Show("Branch Code Should Not Be Empty");
                    return;
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                   // ChkStockQtyNew();
                   // return;




                    if (ChkStockQtyNew() == false)
                    {
                        return;
                    }
                }
                else
                { 
                    if (SW.ChkReverseData("Outward No", "Tbl_STInwardHd", "OutwardNo", TxtLocationCode.Text + "" + TxtOutwardNo.Text + "/" + TxtAccYear.Text, "", "", "Stock Inward") == false)
                    {
                        StrAction = "Update";
                        return;
                    }
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update not allow", SW.strCompanyName);
                        return;
                    }
                    StrAction = "Update";
                }
                if (CmbProcessType.Text == "ST")
                {
                    //GrdDespatch.Tag = "SOSSOOSOOOOOOOOOOOO";
                    GrdIssue.Tag = "OOOOOOOOOOOO";           
                }
                else
                {
                    GrdDespatch.Tag = "OSSSOOSOOOOSSNOOOOOOO";
                    GrdIssue.Tag = "OSSOOOOOOOOO";
                }                             
                if (SW.ValidateForm(this))
                {
                    if (CmbProcessType.Text == "ST")
                    {

                        if (SW.SWGridValidate(GrdIssue))
                        {
                            if (SW.SWGridValidate(GrdOperation))
                            {


                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    if (ChkInnerStockQty() == false)
                                    {
                                        return;
                                    }
                                    ChangeRecord(StrAction);
                                    if (ErrorResult == "No Error")
                                    {
                                        StrAction = "Save";
                                        BtnSubmit.Text = "&Submit";
                                    }
                                }
                            }
                            else
                            {
                                TxtOutwardNo.SelectAll();
                            }
                        }
                    }


                    else
                    {
                        if (SW.SWGridValidate(GrdDespatch))
                        {
                            if (SW.SWGridValidate(GrdIssue))
                            {
                                if (SW.SWGridValidate(GrdOperation))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        if (ChkInnerStockQty() == false)
                                        {
                                            return;
                                        }
                                        ChangeRecord(StrAction);
                                        if (ErrorResult == "No Error")
                                        {
                                            StrAction = "Save";
                                            BtnSubmit.Text = "&Submit";
                                        }
                                    }
                                }
                                else
                                {
                                    TxtOutwardNo.SelectAll();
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
                    SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdOperation.Rows.Clear();
                    GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DTP1.Value = DateTime.Now;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbProcessType.Text = "ST&Process";                    
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSOutwardNo.Clear();
                TxtSJobCard.Clear();
                TxtSSCCode.Clear();
                TxtSSCName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear(); 
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSOutwardNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);               
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtSOutwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("StockOutward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSOutwardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSOutwardNo,LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSOutwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("StockOutward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSOutwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("StockOutward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSOutwardNo_TextChanged(object sender, EventArgs e)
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

        private void TxtSOutwardNo_Leave(object sender, EventArgs e)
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

        private void GrdFillGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void FrmSubDc_Activated(object sender, EventArgs e)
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

            MdlAuto.StrDelete = "1";
            MdlAuto.StrUpate = "1";

        }

        private void GrdFillGrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFillGrid_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOpOk_Click(object sender, EventArgs e)
        {
            try
            {
                String RetItemCode, RetItemName;
                InnerDataOpDel(DtData2);
                int count = GrdOperation.RowCount;

                for (int i = 0; i < GrdOperation.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text+TxtOutwardNo.Text + "/" + TxtAccYear.Text;
                    DRow2 = DtData2.NewRow();
                    DRow2["OutwardNo"] = Convert.ToString(com);
                    DRow2["JobCardNo"] = TxtOpJobCardNo.Text;
                    DRow2["ItemCode"] = TxtOpPartNo.Text;
                    DRow2["OperationCode"] = Convert.ToString(GrdOperation.Rows[i].Cells[0].Value);
                    DRow2["OperationName"] = Convert.ToString(GrdOperation.Rows[i].Cells[1].Value);
                    DRow2["Rate"] = Convert.ToString(GrdOperation.Rows[i].Cells[2].Value);
                    DRow2["SINO"] = Convert.ToInt32(i + 1);
                    DRow2["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                MainVisibleStatus("Enable");
                GrpBoxOp.Visible = false;

                if (ChkRework.Checked == false)
                {

                    if (GrdOperation.RowCount > 1)
                    {
                        String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells[2].Value);
                        // String[] sps1;
                        int RowCount = GrdOperation.RowCount;
                        RetItemCode = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                        RetItemName = SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
                        GrdDespatch.CurrentRow.Cells[11].Value = RetItemCode.ToString();
                        GrdDespatch.CurrentRow.Cells[12].Value = RetItemName.ToString();
                    }
                    int j = GrdDespatch.CurrentCell.RowIndex;
                    GrdDespatch.Rows[j].Cells[13].Selected = true;
                    GrdDespatch.CurrentCell = GrdDespatch.Rows[j].Cells[13];
                }
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOpCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpBoxOp.Visible = false;
                GrdDespatch.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                DTP1.Visible = true;
                //DTP2.Visible = true;
                DTP3.Visible = true;
                label6.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdOperation.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtIssueOk_Click(object sender, EventArgs e)
        {
            try
            {
                double ExpQty = 0;

                ChkStockQty();
                CalExpQty();
                ChkPendingQty();
                

                if (SW.SWGridValidate(GrdIssue))
                {
                  
                    #region Old code
                    //Double a = 0.0, VntQty = 0.0;
                    //int Itemcount = 0;
                    //VntQty = Convert.ToDouble(txtDcQty.Text);
                    //Itemcount = SW.ChkRecordsOne("Tbl_BomDt", "ItemCode", TxtIssPartCode.Text);
                    //if (Itemcount == 1)
                    //{
                    //    a = Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value);
                    //    if (Convert.ToDouble(VntQty) != a)
                    //    {
                    //        MessageBox.Show("Check the Expected Quantity:" + VntQty, SW.strCompanyName);
                    //        return;
                    //    }
                    //}


                    //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                    //{
                    //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
                    //    {
                    //        if (Convert.ToDouble(VntQty) != Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value))
                    //        {
                    //            MessageBox.Show("DC Qty and Excepted Qty Mismatched", SW.strCompanyName);
                    //            return;
                    //        }
                    //    }
                    //}
                    #endregion

                    InnerDataDel(DtData1);

                    int count = GrdIssue.RowCount;
                    for (int i = 0; i < GrdIssue.RowCount - 1; i++)
                    {
                        if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0)
                        {

                            String com = TxtLocationCode.Text + TxtOutwardNo.Text + "/" + TxtAccYear.Text;
                            DRow1 = DtData1.NewRow();
                            DRow1["OutwardNo"] = Convert.ToString(com);
                            DRow1["JobCardNo"] = TxtIssJobCardNo.Text;
                            DRow1["ItemCode"] = TxtIssPartCode.Text;
                            DRow1["GroupCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[0].Value);
                            DRow1["IssueItemCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
                            DRow1["IssueItemName"] = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
                            DRow1["Norms"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
                            DRow1["IssueType"] = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
                            DRow1["JobPndQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[5].Value);
                            DRow1["IssueQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
                            DRow1["Uom"] = Convert.ToString(GrdIssue.Rows[i].Cells[7].Value);
                            DRow1["Rate"] = Convert.ToString(GrdIssue.Rows[i].Cells[8].Value);
                            DRow1["Amount"] = Convert.ToString(GrdIssue.Rows[i].Cells[9].Value);
                            DRow1["ExpectedQty"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                            DRow1["SINo"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
                            DRow1["Scrap"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[11].Value);

                            if (i == 0)
                            {
                                ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                            }
                            else if (ExpQty > Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value))
                            {
                                ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
                            }


                            if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0 && Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value) == 0)
                            {
                                MessageBox.Show("Expteded Qty Misatched", SW.strCompanyName);
                                return;
                            }

                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }


                    }
                    
                    

                    MainVisibleStatus("Enable");
                    GrpBox1.Visible = true;
                    GrpBox2.Visible = true;
                    GrpBox3.Visible = true;
                    GrpBoxIss.Visible = false;
                    GrdDespatch.Visible = true;
                 
                    DTP1.Visible = true;
                    //DTP2.Visible = true;
                    DTP3.Visible = true;
                    label6.Visible = false;
                    LblHelp2.Visible = false;
                    LblDate.Visible = false;

                    //GrdDespatch.CurrentRow.Cells[9].Value = Convert.ToDouble(GrdIssue.CurrentRow.Cells[10].Value);

                   
                        GrdDespatch.CurrentRow.Cells[11].Value = TxtIssPartCode.Text;
                        GrdDespatch.CurrentRow.Cells[12].Value = TxtIssPartName.Text;
                    
                    GrdDespatch.CurrentRow.Cells[13].Value = ExpQty.ToString();
                  //  GrdDespatch.CurrentRow.Cells[4].Value = ExpQty.ToString();
                    
                }
           
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnIssueCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpBoxIss.Visible = false;
                GrdDespatch.Visible = true;
                MainVisibleStatus("Enable");
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                DTP1.Visible = true;
                //DTP2.Visible = true;
                DTP3.Visible = true;
                label6.Visible = false;
                LblHelp2.Visible = false;
                LblDate.Visible = false;
                GrdIssue.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSubDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSubDc.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GrdOperation.Rows.Clear();
                    GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save"; 
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        GrdOperation.Rows.Clear();
                        GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        SW.SWCntrlsClear(this);                      
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CmbProcessType.Text = "ST&Process";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                       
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

        private void TxtIssJobCardNo_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtIssPartCode_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtIssPartName_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void GrdDespatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbProcessType.Text == "ST")
                    {
                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) == "Item Stock")
                        {
                            if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                            {
                                Callsearch("JobCard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            if (GrdDespatch.CurrentCell.ColumnIndex == 2)
                            {
                                Callsearch("JobCard");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else
                    {
                        if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                            FrmV.Show(this);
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOutwardNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSubConCode.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubConCode_TextChanged(object sender, EventArgs e)
        {
            try
            {

                TxtRefNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDcType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void ChkPendingQty()
        {
            if (GrdIssue.CurrentCell.ColumnIndex == 5 || GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value)))
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[5].Value)))
                    {
                        GrdIssue.CurrentRow.Cells[5].Value = 0;
                    }
                    if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[6].Value)))
                    {
                        GrdIssue.CurrentRow.Cells[6].Value = 0;
                    }

                    double POQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[5].Value);
                    double IssQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[6].Value);
                    if (IssQty > (POQty))
                    {
                        MessageBox.Show("Available JobCard Pending Qty " + POQty, SW.strCompanyName);
                        GrdIssue.CurrentRow.Cells[6].Value = "0.0";
                    }
                }


            }
        
        }

        private void CmbDcType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
                SW.VisibleF1Hlp(TxtSLocName, LblHlp, 0);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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
            LblHlp.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSSCName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SSCName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSSCName, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SSCName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SSCName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSSCName_Leave(object sender, EventArgs e)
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

        private void TxtSSCName_TextChanged(object sender, EventArgs e)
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

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
                FrmV.ShowDialog(this);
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
                SW.VisibleF1Hlp(TxtSJobCard,LblHlp,0);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockOutward");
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private bool ChkInnerStockQty()
        {

            bool ChkInnerStockQty = true;

            DataTable DT = new DataTable();
            DT = BL.SelctStockOutwardInnerStock("InnerChk", Convert.ToString(TxtLocationCode.Text + "" + TxtOutwardNo.Text + '/' + TxtAccYear.Text),"", TxtLocationCode.Text, DtData1, DtData1);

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
            return ChkInnerStockQty;
        }




        private bool ChkOperation()
        {

            bool ChkInnerStockQty = true;
            if (GrdOperation.Rows[0].Cells[0].Value == "" || GrdOperation.Rows[0].Cells[0].Value == null)
            {
                ChkInnerStockQty = false;
            }
            else
            {
                ChkInnerStockQty = true;
            }
            
            return ChkInnerStockQty;
        }
        private void TxtRefDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }   
        }

        private void TxtRefDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtRefDate.Text != "")
                {
                    if (TxtRefDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtRefDate.Text);
                        TxtRefDate.Clear();
                        TxtRefDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRefDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtRefDate);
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

        private void CmbProcessType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbProcessType.Text == "ST")
            {
                GrdDespatch.Columns[0].Visible = true;
                GrdDespatch.Columns[5].Visible = true;
                GrdDespatch.Columns[9].Visible = false;
                GrdDespatch.Columns[10].Visible = false;
                GrdDespatch.Columns[11].Visible = false;
                GrdDespatch.Columns[12].Visible = false;
                GrdDespatch.Columns[13].Visible = false;
            }
            else
            {
                GrdDespatch.Columns[0].Visible = false;
                GrdDespatch.Columns[5].Visible = false;
                GrdDespatch.Columns[9].Visible = true;
                GrdDespatch.Columns[10].Visible = true;
                GrdDespatch.Columns[11].Visible = true;
                GrdDespatch.Columns[12].Visible = true;
                GrdDespatch.Columns[13].Visible = true;
            }
        }

        private void GrdFillGrid_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdFillGrid);
        }

        private void GrdFillGrid_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value) != "" || Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value) != null)
                {

                    if (GrdFillGrid.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value);
                        string[] no = sp.Split('/');
                        TxtOutwardNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtOutwardNo.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value);
                        TxtAccYear.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value);
                        CmbProcessType.Enabled = false;
                        ChkRework.Enabled = false;
                        DisplayHeaderTable(sp);
                        DisplayDtTable(sp);
                        DisplayIssueTable(sp, "SelectIssue");
                        DisplayOperationTable(sp, "SelectOp");
                        TbSubDc.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                        TbSubDc.Focus();
                    }
                    else if (GrdFillGrid.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Stock Transfer Outward Note");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("Outward No", "Tbl_STInwardHd", "OutwardNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value), "", "", "Stock Inward"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_STOutwardHd", "OutwardNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value));
                                DeleteDtData = BL.SelectStockOutward(Convert.ToString(GrdFillGrid.CurrentRow.Cells["OutwardNo"].Value), "Delete", LocationCode, "", "", "", "", "", Convert.ToString(GrdFillGrid.CurrentRow.Cells["BranchCode"].Value));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                FillGrid();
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
    }
}