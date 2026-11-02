using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmStockJournal : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        int _intIncNo;
        string StrAction, ErrorResult;

        public FrmStockJournal()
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

        private void CodeGen()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text) && BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_StockJournalHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);

                txtEntNo.Text = "SJ" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                if (SW.SWValidateDate(Convert.ToDateTime(txtEntDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtEntDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Category":
                        SW.SWComSearch("select distinct a.JobCardNo,a.JobCardDate,a.PartCode,a.PartName from Tbl_JobCard a,Tbl_PartStock b where a.JobCardNo=b.JobCardNo and b.Qty>0", "Category", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.PartCode", "Part Code", "a.PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        string sql;
                        if (CmbDcType.Text=="Item Stock")
                        {
                         sql = "select *  from (SELECT A.ItemCode,B.ItemName,SUM(A.Quantity) as Quantity,c.CustomerPartNo FROM Tbl_ItemStock A inner join ViwItemDetails B on  A.ItemCode=B.ItemCode and b.MainGroup<>'FG' left join Tbl_ItemHd c on B.ItemCode=c.ItemCode  where   A.LocationCode='" + TxtLocationCode.Text + "'   and a.Quantity > 0  group by A.ItemCode,B.ItemName,c.CustomerPartNo) as a";
                         SW.SWComSearch(sql, "Item", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "Quantity", "Quantity", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "FG Stock")
                        {
                            sql = "select *  from (SELECT A.ItemCode,B.ItemName,SUM(A.Quantity) as Quantity,c.CustomerPartNo FROM Tbl_FinalStock A inner join ViwItemDetails B on  A.ItemCode=B.ItemCode  and b.MainGroup='FG' left join Tbl_ItemHd c on B.ItemCode=c.ItemCode where   A.LocationCode='" + TxtLocationCode.Text + "'    and a.Quantity > 0  group by A.ItemCode,B.ItemName,c.CustomerPartNo) as a";
                            SW.SWComSearch(sql, "Item", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "Quantity", "Quantity", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbDcType.Text == "Scrap Stock")
                        {
                            sql = "select *  from (SELECT A.ItemCode,B.ItemName,SUM(A.Qty) as Quantity,c.CustomerPartNo FROM Tbl_ScrapStock A inner join ViwItemDetails B on  A.ItemCode=B.ItemCode  and b.MainGroup<>'FG' left join Tbl_ItemHd c on B.ItemCode=c.ItemCode where   A.LocationCode='" + TxtLocationCode.Text + "'    and a.Qty > 0  group by A.ItemCode,B.ItemName,c.CustomerPartNo) as a";
                            SW.SWComSearch(sql, "Item", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "Qty", "Quantity", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ConvItem":
                        if (Convert.ToString(GrdStkJournal.CurrentRow.Cells[1].Value) == "Item Stock")
                        //if (CmbDcType.Text == "Item Stock")
                        {
                            SW.SWComSearch("SELECT distinct  A.ItemCode,A.ItemName,A.UOM ,a.CustomerPartNo from Tbl_ItemHd  a where a.ItemCode in(select distinct ItemCode from Tbl_ItemApproval) and a.ItemCode!='" + TxtItemCode.Text + "' and a.MainGroup<>'FG' ", "ConvItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "A.UOM","UOM","a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else  if (Convert.ToString(GrdStkJournal.CurrentRow.Cells[1].Value) == "FG Stock")
                        //else if (CmbDcType.Text == "FG Stock")
                        {
                            SW.SWComSearch("SELECT distinct  A.ItemCode,A.ItemName,A.UOM ,a.CustomerPartNo from Tbl_ItemHd  a where a.ItemCode in(select distinct ItemCode from Tbl_ItemApproval) and a.ItemCode!='" + TxtItemCode.Text + "' and a.MainGroup='FG' ", "ConvItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "A.UOM", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");  
                        }
                        else  if (Convert.ToString(GrdStkJournal.CurrentRow.Cells[1].Value) == "Scrap Stock")
                        //else if (CmbDcType.Text == "Scrap Stock")
                        {
                            SW.SWComSearch("SELECT distinct  A.ItemCode,A.ItemName,A.UOM ,a.CustomerPartNo from Tbl_ItemHd  a where a.ItemCode in(select distinct ItemCode from Tbl_ItemApproval) and a.ItemCode!='" + TxtItemCode.Text + "' and a.MainGroup<>'FG' ", "ConvItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "A.UOM", "UOM", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Material":
                        SW.SWComSearch("select a.OpCode,a.OpName,b.PartCode,a.RetItemName,b.Qty from Tbl_FlowProcessDt a,Tbl_PartStock b where a.RetItemCode=b.PartCode and b.qty>0 and a.PartCode='" + TxtItemCode.Text + "' and b.JobCardNo='" + TxtJobCardNo.Text + "'", "Material", "a.Opcode", "a.OpName", this, "where", "Operation Code", "Operation Name", "Desc", "b.PartCode", "Return ItemCode", "a.RetItemName", "Return ItemName", "b.Qty", "Quantity", "", "", "", "", "", 0, "");
                        break;
                    case "Job":
                        SW.SWComSearch("select distinct a.JobCardNo,b.OpCode,b.OpName,b.RetItemCode,b.RetItemName,b.OpNo from Tbl_JobCard a,Tbl_FlowProcessDt b,Tbl_Part c where a.PartCode=b.PartCode and a.PartCode=c.PartNo and b.PartCode=c.PartNo and C.Conversion=1", "Job", "a.JobCardNo", "b.OpCode", this, "where", "JobCard No", "Operation Code", "Desc", "b.OpName", "Operation Name", "b.RetItemCode", "Return Item Code", "b.RetItemName", "Return Item Name", "b.OpNo", "Operation No", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("select EntryNo,EntryDate from Tbl_StockJournalHd where AccYear='" + MdlAuto.StrAccYear + "'", "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                        case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtQuantity.Text = Convert.ToDouble(FrmView.ListSubVar1).ToString();
                        break;

                    case "Category":
                        TxtJobCardNo.Text = FrmView.listvar;
                        TxtJobCardDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TxtOperationCode.Focus();
                        break;

                    case "Material":
                        TxtOperationCode.Text = FrmView.listvar;
                        TxtOperationName.Text = FrmView.ListSubVar;
                        TxtReturnItemCode.Text = FrmView.ListSubVar1;
                        TxtReturnItemName.Text = FrmView.ListSubVar2;
                        TxtQuantity.Text = FrmView.ListSubVar3;
                        break;

                    //case "Job":
                    //    int RowCount = GrdStkJournal.RowCount;
                    //    if ((GrdStkJournal.CurrentCell.RowIndex + 1) == RowCount)
                    //    {
                    //        if (SW.SWGridCheckReaptedTwo(GrdStkJournal, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                    //        {
                    //            RowCount = GrdStkJournal.RowCount;
                    //            GrdStkJournal.Rows.Add();
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                    //            GrdStkJournal.Rows[RowCount - 1].Cells[6].Selected = true;
                    //            GrdStkJournal.CurrentCell = GrdStkJournal.Rows[RowCount - 1].Cells[6];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("This JobCard No and Operation Already Exist");
                    //        }
                    //    }
                    //    else
                    //    {
                    //        if (SW.SWGridCheckReaptedTwo(GrdStkJournal, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                    //        {
                    //            RowCount = GrdStkJournal.RowCount;
                    //            GrdStkJournal.Rows.Add();
                    //            GrdStkJournal.CurrentRow.Cells[0].Value = FrmView.listvar;
                    //            GrdStkJournal.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                    //            GrdStkJournal.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                    //            GrdStkJournal.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                    //            GrdStkJournal.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                    //            GrdStkJournal.CurrentRow.Cells[5].Value = FrmView.ListSubVar4;
                    //            GrdStkJournal.CurrentRow.Cells[6].Selected = true;
                    //            GrdStkJournal.CurrentCell = GrdStkJournal.CurrentRow.Cells[6];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("This JobCard No and Operation Already Exist");
                    //        }
                    //    }
                    //    break;

                    case "ConvItem":
                        int RowCount = GrdStkJournal.RowCount;
                       
                        if ((GrdStkJournal.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdStkJournal, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                            {
                                RowCount = GrdStkJournal.RowCount;
                                GrdStkJournal.Rows.Add();
                                GrdStkJournal.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdStkJournal.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GrdStkJournal.CurrentRow.Cells[4].Value = 0.00;
                                //GrdStkJournal.CurrentCell = GrdStkJournal.CurrentRow.Cells[4];
                                //GrdStkJournal.CurrentCell = GrdStkJournal.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist");
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdStkJournal, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                            {
                                RowCount = GrdStkJournal.RowCount;
                                GrdStkJournal.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GrdStkJournal.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                GrdStkJournal.CurrentRow.Cells[4].Value = 0.00;
                                //GrdStkJournal.CurrentRow.Cells[4].Selected = true;
                                //GrdStkJournal.CurrentCell = GrdStkJournal.CurrentRow.Cells[4];
                                //GrdStkJournal.CurrentCell = GrdStkJournal.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist");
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
        private void ChangeRecord()
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertHeader(Type);
                }
                else if (StrAction == "Update")
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectStockJournal(Convert.ToString(GrdSStkJournal.CurrentRow.Cells[0].Value), "Delete","","");
                    Type = "Insert";
                    InsertHeader(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertHeader(String FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_StockJournalHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntNo.Text = "SJ" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtLocationCode.Text +txtEntNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ToStockLocation", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConvItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConvItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConvQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ConvRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdStkJournal.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = com;
                DRow["ToStockLocation"] = Convert.ToString(GrdStkJournal.Rows[i].Cells[1].Value);
                DRow["ConvItemCode"] = Convert.ToString(GrdStkJournal.Rows[i].Cells[2].Value);
                DRow["ConvItemName"] = Convert.ToString(GrdStkJournal.Rows[i].Cells[3].Value);
                DRow["ConvQty"] = Convert.ToDouble(GrdStkJournal.Rows[i].Cells[4].Value);
                DRow["ConvRate"] = Convert.ToDouble(GrdStkJournal.Rows[i].Cells[5].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.StockJournal(com.ToString(), txtEntDate.Text, _intIncNo.ToString(), txtAccYear.Text, MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),TxtItemCode.Text,TxtQuantity.Text, TxtTotalQty.Text,TxtRate.Text,FlagType,TxtLocationCode.Text,txtRemark.Text, DtAllocate,CmbDcType.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdStkJournal.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Stock Journal");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                if (TxtQuantity.Text == "") TxtQuantity.Text = "0.000000";
                if (TxtTotalQty.Text == "") TxtTotalQty.Text = "0.00";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                TxtJobCardNo.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdStkJournal))
                    {
                        Double  TotalQty, TxtTotQty = 0;
                        //Qty = Convert.ToDouble(TxtQuantity.Text);
                        for (int i = 0; i < GrdStkJournal.RowCount - 1; i++)
                        {
                            TotalQty = Convert.ToDouble(GrdStkJournal.Rows[i].Cells[4].Value);
                            TxtTotQty = TxtTotQty + TotalQty;
                        }
                        TxtTotalQty.Text = TxtTotQty.ToString();
                        if (Convert.ToDouble(TxtTotalQty.Text) == Convert.ToDouble(TxtQuantity.Text))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Quantity should be equal to Total Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Stock Journal");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdStkJournal.Rows.Clear();
                    StrAction = "Save";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                   // FillGrid();
                    if (TxtQuantity.Text == "") TxtQuantity.Text = "0.000000";
                    if (TxtTotalQty.Text == "") TxtTotalQty.Text = "0.00";
                    GrdStkJournal.Focus();
                    BtnSubmit.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdSStkJournal.Rows.Clear();
                if (TxtSEntryNo.Text != "")
                {
                    DataTable DT = new DataTable();
                    DT = BL.SelectStockJournal(FrmView.listvar, "textChanged", "", "");
                    GrdSStkJournal.DataSource = DT;
                    //int row = DT.Rows.Count;
                    //if (row > 0)
                    //{
                         
                    //        for (int i = 0; i < row; i++)
                    //        {
                    //            GrdSStkJournal.Rows.Add();
                    //            GrdSStkJournal.Rows[i].Cells[0].Value = DT.Rows[i]["EntryNo"].ToString();
                    //            GrdSStkJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    //            GrdSStkJournal.Rows[i].Cells[2].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                    //            GrdSStkJournal.Rows[i].Cells[3].Value = DT.Rows[i]["ConvItemName"].ToString();
                    //            GrdSStkJournal.Rows[i].Cells[4].Value = DT.Rows[i]["Quantity"].ToString();
                    //        }
                        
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

        private void FillGrid()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectStockJournal("", "Fill","",MdlAuto.StrAccYearNew);

            int row = Dt.Rows.Count;
            if (row > 0)
            {
                GrdSStkJournal.AutoGenerateColumns = false;
                GrdSStkJournal.DataSource = Dt;
                SW.SWRowHeaderNo(GrdSStkJournal);
            }
            else
            {
                GrdSStkJournal.AutoGenerateColumns = false;
                GrdSStkJournal.DataSource = Dt;
                GrdSStkJournal.Refresh();
            }


            //int row = Dt.Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdSStkJournal.Rows.Add();
            //        GrdSStkJournal.Rows[i].Cells[0].Value = Dt.Rows[i]["EntryNo"].ToString();
            //        GrdSStkJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
            //        GrdSStkJournal.Rows[i].Cells[2].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", Dt.Rows[i]["ItemCode"].ToString());
            //        GrdSStkJournal.Rows[i].Cells[3].Value = Dt.Rows[i]["ConvItemName"].ToString();
            //        GrdSStkJournal.Rows[i].Cells[4].Value = Dt.Rows[i]["Quantity"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {
           
            DataTable Dt = new DataTable();
            Dt = BL.SelectStockJournal("", "ShowFill", "", MdlAuto.StrAccYearNew);

            int row = Dt.Rows.Count;
            if (row > 0)
            {
                GrdSStkJournal.AutoGenerateColumns = false;
                GrdSStkJournal.DataSource = Dt;
                SW.SWRowHeaderNo(GrdSStkJournal);
            }
            else
            {
                GrdSStkJournal.AutoGenerateColumns = false;
                GrdSStkJournal.DataSource = Dt;
                GrdSStkJournal.Refresh();
            }
            
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectStockJournal(EntryNo, "SelectHd","","");
                if (Dt.Rows.Count > 0)
                {
                    if (Convert.ToString(Dt.Rows[0]["EntryDate"]) == "")
                    {
                        txtEntDate.Text = "";
                    }
                    else
                    {
                        txtEntDate.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                    }

                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    txtRemark.Text = Dt.Rows[0]["Remarks"].ToString();

                    CmbDcType.Text = Dt.Rows[0]["StockLocation"].ToString();


                    TxtItemCode.Text = Dt.Rows[0]["ItemCode"].ToString();
                    TxtItemName.Text = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", Dt.Rows[0]["ItemCode"].ToString());
                    TxtQuantity.Text = Dt.Rows[0]["Quantity"].ToString();
                    TxtTotalQty.Text = Dt.Rows[0]["TotalQty"].ToString();
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                 GrdStkJournal.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectStockJournal(EntryNo, "SelectDt","","");
                int row = Dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdStkJournal.Rows.Add();
                        //GrdStkJournal.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ConvJobCardNo"].ToString();
                        GrdStkJournal.Rows[i].Cells[1].Value = Dt.Rows[i]["ToStockLocation"].ToString();
                        GrdStkJournal.Rows[i].Cells[2].Value = Dt.Rows[i]["ConvItemCode"].ToString();
                        GrdStkJournal.Rows[i].Cells[3].Value = Dt.Rows[i]["ItemName"].ToString();
                        GrdStkJournal.Rows[i].Cells[4].Value = Dt.Rows[i]["ConvQty"].ToString();
                        GrdStkJournal.Rows[i].Cells[5].Value = Dt.Rows[i]["ConvRate"].ToString();
                        //GrdStkJournal.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["ConvOpNo"].ToString();
                        //GrdStkJournal.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["ConvQty"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void SubTotal()
        //{
        //    Double _Qty, _TotalQty;
        //    _TotalQty = 0;
        //    for (int i = 0; i < GrdStkJournal.RowCount - 1; i++)
        //    {
        //        _Qty = Convert.ToDouble(GrdStkJournal.Rows[i].Cells[6].Value);
        //        _TotalQty = _TotalQty + _Qty;
        //    }
        //    TxtTotalQty.Text = _TotalQty.ToString();
        //    CheckStockQty();
        //}

        private void CheckStockQty()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtQuantity.Text == "") TxtQuantity.Text = "0.000000";
                if (TxtTotalQty.Text == "") TxtTotalQty.Text = "0.00";
                Double Qty, TotalQty, TxtTotQty = 0;
                //Qty = Convert.ToDouble(TxtQuantity.Text);
                for (int i = 0; i < GrdStkJournal.RowCount - 1; i++)
                {
                    TotalQty = Convert.ToDouble(GrdStkJournal.Rows[i].Cells[4].Value);
                    Qty = Convert.ToDouble(TxtQuantity.Text);
                    if (TotalQty != 0)
                    {
                        if (TotalQty != Qty && TxtQuantity.Text != "0.000000")
                        {
                            MessageBox.Show("Quantity should be equal to Stock Quantity:" + Qty, SW.strCompanyName);
                            GrdStkJournal.Rows[i].Cells[4].Value = Qty.ToString();
                            return;
                        }
                    }
                    TxtTotQty = TxtTotQty + TotalQty;
                }
                TxtTotalQty.Text = TxtTotQty.ToString();
            }
        }

        private void CheckMaxQty()
        {
            Double Qty, MaxQty;
            if (CmbDcType.Text == "Item Stock")
            {
                Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", TxtItemCode.Text, "LocationCode", TxtLocationCode.Text));
            }
            else
            {
                Qty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_FinalStock", "ItemCode", TxtItemCode.Text, "LocationCode", TxtLocationCode.Text));    
            }
            
            MaxQty = Convert.ToDouble(TxtQuantity.Text);
            if (BtnSubmit.Text == "&Submit")
            {
                if (MaxQty > Qty)
                {
                    MessageBox.Show("Quantity should not be greater than Stock Quantity:" + Qty, SW.strCompanyName);
                    TxtQuantity.Text = Qty.ToString();
                    return;
                }
            }
            else
            {
                Double EditQty;
                EditQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "Tbl_StockJournalHd", "ItemCode", TxtItemCode.Text, "EntryNo", TxtLocationCode.Text + txtEntNo.Text + "/"+txtAccYear.Text));
                if (MaxQty > (Qty + EditQty))
                {
                    MessageBox.Show("Quantity should not be greater than Stock Quantity:" + Qty, SW.strCompanyName);
                    TxtQuantity.Text = EditQty.ToString();
                    return;
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid1();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockJournal_Load(object sender, EventArgs e)
        {
            try
            {
                

                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdStkJournal);
                SW.SWRowHeaderNo(GrdStkJournal);
                SW.SWGridColor(GrdSStkJournal);
                SW.SWRowHeaderNo(GrdSStkJournal);
                SW.SetFunctionalrights("Stores", "Stock Journal");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                //FillGrid();
                if (TxtQuantity.Text == "") TxtQuantity.Text = "0.000000";
                if (TxtTotalQty.Text == "") TxtTotalQty.Text = "0.00";
                TxtJobCardNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockJournal_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Stock Journal");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockJournal_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TabPartConv_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabPartConv.SelectedTab.Text == "Edit")
                {
                    GrdStkJournal.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdStkJournal.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        BtnSubmit.Enabled = true;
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

        private void GrdSStkJournal_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                 
                    if (GrdSStkJournal.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Journal");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdSStkJournal.CurrentRow.Cells["EntryNo"].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtEntNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        txtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdSStkJournal.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdSStkJournal.CurrentRow.Cells["EntryNo"].Value));
                        TabPartConv.SelectedTab = Add;
                        txtEntNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        //BtnSubmit.Text = "&View";
                        BtnSubmit.Enabled = false;
                    }
                     
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSStkJournal_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSStkJournal);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSStkJournal_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSStkJournal);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCodeGen();
                //GrdStkJournal.CurrentRow.Cells[1].Value = "FG Stock";
                if (GrdStkJournal.CurrentCell.ColumnIndex == 2)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdStkJournal.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                lblRowIns.Visible = true;
                if (GrdStkJournal.CurrentCell.ColumnIndex == 0 || GrdStkJournal.CurrentCell.ColumnIndex == 1 || GrdStkJournal.CurrentCell.ColumnIndex == 2 || GrdStkJournal.CurrentCell.ColumnIndex == 3)
                {
                    CheckStockQty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdStkJournal.CurrentCell.ColumnIndex == 2)
                {
                    lblhelp1.Visible = false;
                }
                if (GrdStkJournal.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                lblRowIns.Visible = false;
                if (GrdStkJournal.CurrentCell.ColumnIndex == 0 || GrdStkJournal.CurrentCell.ColumnIndex == 1 || GrdStkJournal.CurrentCell.ColumnIndex == 2 || GrdStkJournal.CurrentCell.ColumnIndex == 3 || GrdStkJournal.CurrentCell.ColumnIndex == 4)
                {
                    CheckStockQty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdStkJournal.CurrentCell.ColumnIndex == 2)//&& GrdStkJournal.CurrentRow.Index==0)
                {
                    Callsearch("ConvItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                    FrmV.Show(this);
                }   
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                //if (CmbDcType.Text == "FG Stock")
                //{
                   
                //    foreach (DataGridViewRow row in GrdStkJournal.Rows)
                //    {
                //        DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
                //        cell.DataSource = new string[] { "FG Stock" };
                //    }
                //}
                //else if (CmbDcType.Text == "Scrap Stock")
                //{
                //    foreach (DataGridViewRow row in GrdStkJournal.Rows)
                //    {
                //        DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
                //        cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
                //    }
                //}
                //else if (CmbDcType.Text == "Item Stock")
                //{
                //    foreach (DataGridViewRow row in GrdStkJournal.Rows)
                //    {
                //        DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
                //        cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
                //    }
                //}
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                 //   SW.SWGridLastColRowGen(GrdStkJournal, 1, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdStkJournal.CurrentCell.ColumnIndex == 2)// && GrdStkJournal.CurrentRow.Index==0)
                
                    {
                        Callsearch("ConvItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.Show(this);
                    }   
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdStkJournal);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdStkJournal.Rows.Insert(GrdStkJournal.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdStkJournal);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdStkJournal.CurrentCell.ColumnIndex == 2)// && GrdStkJournal.CurrentRow.Index == 0)
                    {
                        Callsearch("ConvItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.Show(this);
                    }   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkJournal_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdStkJournal);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCodeGen()
        {
            try
            {
                if (txtEntNo.Text != "")
                {
                    if (GrdStkJournal.CurrentCell.ColumnIndex == 0 || GrdStkJournal.CurrentCell.ColumnIndex == 1)
                    {
                        if (GrdStkJournal.RowCount > 0)
                        {
                            for (int i = 0; i < GrdStkJournal.RowCount; i++)
                            {
                                GrdStkJournal.Rows[i].Cells[0].Value = txtEntNo.Text + "-" + Convert.ToString(i + 1) + "/" + txtAccYear.Text;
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

        private void GrdStkJournal_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdStkJournal);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtJobCardNo, lblhelp, 0);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.Show(this);
                        e.Handled = true;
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtOperationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtOperationCode, lblhelp, 0);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.Show(this);
                        e.Handled = true;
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

        private void TxtOperationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtJobCardDate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbDcType.Text == "")
                        {
                            MessageBox.Show("Stock Location Should Not Be Empty", SW.strCompanyName);
                            return;
                        }
                        else
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                            FrmV.Show(this);
                            e.Handled = true;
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbDcType.Text == "")
                    {
                        MessageBox.Show("Stock Location Should Not Be Empty", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOperationName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOperationName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtReturnItemCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtReturnItemCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtReturnItemName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtReturnItemName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtQuantity_Leave(object sender, EventArgs e)
        {
            try
            {
                CheckMaxQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuantity_Validated(object sender, EventArgs e)
        {
            try
            {
                CheckMaxQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntDate_Enter(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntDate_KeyPress(object sender, KeyPressEventArgs e)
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
                //        SW.SWDate(keyascii, txtEntDate);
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbDcType.Text == "")
                    {
                        MessageBox.Show("Stock Location Should Not Be Empty", SW.strCompanyName);
                        return;
                    }
                    else
                    {

                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls5, lblhelp, 0);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuantity_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtQuantity.Text,e);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp2.Visible = true;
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
               
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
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
                
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockJournal");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
                    }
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp2.Visible = false;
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

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void CmbDcType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdSStkJournal_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdSStkJournal);
        }

        private void CmbDcType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if(CmbDcType.Text == "ItemStock")
            //{
            //    int RowCount;
            //    RowCount = GrdStkJournal.RowCount;
            //    GrdStkJournal.Rows.Add();
                
            //}
        }

        private void CmbDcType_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (CmbDcType.Text == "FG Stock")
            //    {

            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "FG Stock" };
            //        }


            //    }
            //    else if (CmbDcType.Text == "Scrap Stock")
            //    {
            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
            //        }

            //    }
            //    else if (CmbDcType.Text == "Item Stock")
            //    {
            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
            //        }
            //    }
            //}
        }

        private void GrdStkJournal_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (CmbDcType.Text == "FG Stock")
            //    {

            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "FG Stock" };
            //        }


            //    }
            //    else if (CmbDcType.Text == "Scrap Stock")
            //    {
            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
            //        }

            //    }
            //    else if (CmbDcType.Text == "Item Stock")
            //    {
            //        foreach (DataGridViewRow row in GrdStkJournal.Rows)
            //        {
            //            DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)(row.Cells[1]);
            //            cell.DataSource = new string[] { "Item Stock", "Scrap Stock" };
            //        }
            //    }
            //}
        }
    }
}
        
    
