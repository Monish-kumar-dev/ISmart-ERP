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
    public partial class FrmStockTransfer : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable DtData1, DtData2, DtDataPO;
        DataTable DtData3;
        DataRow DRow4 = null;
        DataRow DRow5 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocatePO = new DataTable();
        DataRow DRow1, DRow3, DRowPO;
        bool Flag = true;
        public FrmStockTransfer()
        {
            InitializeComponent();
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
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String TransferNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string PO = Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value);
                DS = BL.SelectStockworkcenter("SelectHd", TransferNo);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    string[] no = PO.Split('/');
                    TxtSTInwardNo.Text = no[0].Substring(no[0].Length - 8, 8);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["TransferDate"]) == "")
                    {
                        TxtSTInwardDate.Text = "";
                    }
                    else
                    {
                        TxtSTInwardDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["TransferDate"]).ToString("dd/MM/yyyy"));
                    }
                    //TxtSTInwardNo.Text = DS.Tables[0].Rows[0]["OutwardNo"].ToString();
                    //if (Convert.ToString(DS.Tables[0].Rows[0]["OutwardDate"]) == "")
                    //{
                    //    TxtSTInwardDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtSTInwardDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["OutwardDate"]).ToString("dd/MM/yyyy"));
                    //}
                    TxtFromLoc.Text = DS.Tables[0].Rows[0]["FromLocation"].ToString();
                    TxtFromLocName.Text = SW.SWGet_Name("WorkCenterName", "Tbl_workcenter", "WorkCenterCode", TxtFromLoc.Text);
                    TxtToLoc.Text = DS.Tables[0].Rows[0]["ToLocation"].ToString();
                    TxtToLocName.Text = SW.SWGet_Name("WorkCenterName", "Tbl_workcenter", "WorkCenterCode", TxtToLoc.Text);
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    ////TxtToLoc.Text = DS.Tables[0].Rows[0]["ToLocation"].ToString();
                    // CmbProcessType.Text = DS.Tables[0].Rows[0]["ProcessType"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String TransferNo)
        {
            try
            {
                GrdSCGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectStockworkcenter("SelectDt", TransferNo);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSCGrn.Rows.Add();
                        GrdSCGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdSCGrn.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        GrdSCGrn.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        //GrdSCGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GrdSCGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["StockQty"].ToString();
                        GrdSCGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["TransferQty"].ToString();
                        GrdSCGrn.Rows[i].Cells[5].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        //GrdSCGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Uom"].ToString();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "TransferNo":

                        SW.SWComSearch("select TransferNo,TransferDate,FromLocation,ToLocation from Tbl_StockTransferWcHd ", "TransferNo", "TransferNo", "TransferDate", this, "", "Transfer No", "Transfer Date", "Desc", "FromLocation", "From Workcenter Location", "ToLocation", "To Workcenter Location", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "ItemCode":

                        SW.SWComSearch("select a.ItemCode,b.ItemName,b.CustomerPartNo,b.uom,sum(a.Quantity) Quantity from Tbl_ItemStock a inner join Tbl_ItemHd b on a.ItemCode=b.ItemCode where a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' and  WorkCenterCode= '" + TxtFromLoc.Text + "'  group by a.ItemCode,b.ItemName,b.CustomerPartNo,b.uom ", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "uom", "uom", "Quantity", "Stock Quantity", "", "", "", "", "", 0, "");

                        break;
                    case "FromLocation":

                        SW.SWComSearch("select WorkCenterCode,WorkCenterName from tbl_workcenter  where WorkCenterCode <> '" + TxtToLoc.Text + "'", "FromLocation", "WorkCenterCode", "WorkCenterName", this, "", "Work Center Code", "Work Center Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "FromLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "ToLocation":
                        SW.SWComSearch("select WorkCenterCode,WorkCenterName from tbl_workcenter where WorkCenterCode <> '" + TxtFromLoc.Text + "'", "ToLocation", "WorkCenterCode", "WorkCenterName", this, "", "Work Center Code", "Work Center Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'and B.LocationCode <>'" + TxtFromLoc.Text + "'", "ToLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("TransferNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("TransferQty", typeof(double)));


            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TransferNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtSTInwardNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[0].Value);
                DRow["StockQty"] = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[3].Value).ToString();
                DRow["TransferQty"] = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value).ToString();

                // DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate = DtData;

            DtInsert = BL.InsertStock(TxtLocationCode.Text + ""+TxtSTInwardNo.Text + "/" + TxtAccYear.Text, TxtSTInwardDate.Text, TxtAccYear.Text, _intIncNo, TxtRemarks.Text, TxtFromLoc.Text, TxtToLoc.Text,
             SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate, TxtLocationCode.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdSCGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Stock Transfer WorkCenter");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //CmbMaterialType.SelectedIndex = -1;
                CodeGen();
                BtnSubmit.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectStockworkcenter(MdlAuto.StrAccYear, "ShowFill");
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

               /* for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TransferNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransferDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["FromLocation"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ToLocation"]).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdOperation);*/
            
        }
        private void FillGrid()
        {
           // GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectStockworkcenter("Fill", "");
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
               /* for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TransferNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransferDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["FromLocation"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ToLocation"].ToString();
                }*/
               
            
        }
        private void FrmStockTransfer_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Stock Transfer WorkCenter");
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

        private void FrmStockTransfer_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdSCGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSCGrn);
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Transfer WorkCenter");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value);
                        //string[] sps;
                        //sps = sp.Split("/".ToCharArray());
                        //TxtSTInwardNo.Text = sps[0].Substring(sps[0].Length - 8, 8);
                        //TxtAccYear.Text = sps[1];
                        //CmbProcessType.Enabled = false;
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value));
                        //DisplayDCTable(Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value), "SelectDc");
                        TbSCGRN.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = false;
                        TbSCGRN.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Stock Transfer WorkCenter");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteStockworkcenter("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells["TransferNo"].Value));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FillGrid();
                            //CmbProcessType.Enabled = true;
                        }
                    }
                    //SW.SWRowHeaderNo(GrdSCGrn);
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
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
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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
        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_StockTransferWcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtSTInwardNo.Text = "TRA" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                }
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_StockTransferWcHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtSTInwardNo.Text = "TRA" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtSTInwardDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtSTInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtSTInwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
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
                    case "FromLocation":
                   
                        TxtFromLoc.Text = FrmView.listvar;
                        TxtFromLocName.Text = FrmView.ListSubVar;             
                                  
                        break;
                    case "ToLocation":
                        TxtToLoc.Text = FrmView.listvar;
                        TxtToLocName.Text = FrmView.ListSubVar;

                        break;
                    case "TransferNo":
                        TxtInwardNo.Text = FrmView.listvar;
                        break;
                    case "ItemCode":
                        int RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex +1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdSCGrn, FrmView.listvar, 0))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                GrdSCGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar3;

                                //GrdSCGrn.Rows[RowCount - 1].Cells[3].Selected = true;
                                // GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("This  Item Code are Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSCGrn, FrmView.listvar, 0))
                            {
                                 GrdSCGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                 GrdSCGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                 GrdSCGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                 GrdSCGrn.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                 GrdSCGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar3;

                                GrdSCGrn.CurrentRow.Cells[4].Selected = true;
                                GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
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


        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 0)
                {

                    //if (TxtLocationCode.Text == "")
                    //{
                    //    MessageBox.Show("Select Location Code");
                    //    return;
                    //}

                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
                    FrmV.Show(this);
                }
                //if (GrdRetDc.CurrentCell.ColumnIndex == 4)
                //{
                //    Callsearch("UOM");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Dc");
                //    FrmV.Show(this);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNo(GrdSCGrn);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    String ss = "";
                    for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                    {

                        ss = SW.SWGet_NameTwo("Itemcode", "Tbl_ItemWorkcenter", "Itemcode", Convert.ToString(GrdSCGrn.Rows[i].Cells[0].Value), "WorkcenterCode", TxtToLoc.Text);
                        if (ss == "")
                        {
                            MessageBox.Show("Item Code is not Mapped with To Locaction");
                            return;
                        }
                    }

                    if (SW.ChkRepeatData("Tbl_StockTransferWcHd", "TransferNo", TxtLocationCode.Text + TxtSTInwardNo.Text + '/' + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                        GrdSCGrn.Tag = "SOOONO";
                    }
                }
                else
                {
                    StrAction = "Update";
                    GrdSCGrn.Tag = "SOOONO";
                }
                //if (CmbProcessType.Text == "ST&Process")
                //{
                //    if (ChkInnerGridQty(DtData1) == false)
                //    {
                //        return;
                //    }
                //    GrdSCGrn.Tag = "OSSSOOOOSOO";
                //}
                //else
                //{
                //    GrdSCGrn.Tag = "OOSSOOOOSOO";
                //}
                //if (SW.ValidateForm(this))
                //{
                    if (SW.SWGridValidate(GrdSCGrn))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }

                    }
                }
            //}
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
                    SW.SetFunctionalrights("Stores", "Stock Transfer WorkCenter");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    //DtData1.Rows.Clear();
                    //GrdDc.Rows.Clear();
                    GrdSCGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    //CmbProcessType.Text = "ST&Process";
                    CodeGen();
                    TxtLocationCode.Focus();
                    BtnSubmit.Enabled = true;
                    //CmbProcessType.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSTInwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtInwardNo.Clear();
                FillGrid1();
                //TxtInwardNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockTransfer_Load(object sender, EventArgs e)
        {
            //FillGrid();
            SW.SWRowHeaderNo(GrdSCGrn);
            SW.SWGridColor(GrdSCGrn);
            SW.SWGridColor(GrdOperation);
        }

        private void TxtInwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TransferNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtInwardNo, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TransferNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtInwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TransferNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtInwardNo_Leave(object sender, EventArgs e)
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

        private void TxtInwardNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
               // GrdOperation.Rows.Clear();
                if (TxtInwardNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectStockworkcenter("Textchanged", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNo(GrdOperation);

                      /*  for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["TransferNo"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransferDate"]).ToString("dd/MM/yyyy");
                            GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["FromLocation"].ToString();
                            GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ToLocation"].ToString();
                            // GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                        }*/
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

        private void TxtFromLoc_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtFromLoc_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void TxtFromLoc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FromLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtFromLoc_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromLoc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FromLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtFromLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtFromLoc_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToLoc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtToLoc_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToLoc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtToLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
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

        private void TxtToLoc_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 0)
                {

                    //if (TxtLocationCode.Text == "")
                    //{
                    //    MessageBox.Show("Select Location Code");
                    //    return;
                    //}

                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "workcenterstock");
                    FrmV.Show(this);
                }


                //if (e.KeyCode == Keys.Enter)
                //{
                //    e.SuppressKeyPress = true;
                //    SW.SWGridLastColRowGen(GrdSCGrn, 0, 13);
                //}
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdSCGrn.RowCount > 1)
                    {
                        SW.STRowDelete(GrdSCGrn);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCGrn.Rows.Insert(GrdSCGrn.CurrentRow.Index, DataGrid);
                }
                }
            SW.SWRowHeaderNo(GrdSCGrn);
            }
        

        private void GrdSCGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void LblS4_Click(object sender, EventArgs e)
        {

        }

        private void GrdSCGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSCGrn);
        }

        private void GrdSCGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSCGrn);
        }

        private void GrdSCGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdSCGrn.Rows[i].Cells[0].Value)!="") 
                {
                    if (Convert.ToDouble(GrdSCGrn.Rows[i].Cells[3].Value) < Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value))
                    {
                        MessageBox.Show("Transfer Quantity is Greater than Stock Quantity");
                        GrdSCGrn.Rows[i].Cells[4].Value ="0.00";
                    }
                }
            }
        }

        private void GrdSCGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
           
            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdSCGrn.Rows[i].Cells[0].Value)!="") 
                {
                    if (Convert.ToDouble(GrdSCGrn.Rows[i].Cells[3].Value) < Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value))
                    {
                        MessageBox.Show("Transfer Quantity is Greater than Stock Quantity");
                        GrdSCGrn.Rows[i].Cells[4].Value ="0.00";
                    }
                }
            }
        }
    }
}
