using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmPartStkReConcilation : Form
    {
        SWOTCommon SW = new SWOTCommon();        
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        int IncNo;

        public FrmPartStkReConcilation()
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
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_PartStkReconHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "PR" + Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        private void CodeGenNew()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_PartStkReconHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "PR" + Convert.ToString(string.Format("{0:D5}", IncNo));
               
            }
        }

        private void InsertData()
        {

            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("StkQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("BinNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["MainGroupCode"] = Convert.ToString(GridGrn.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[2].Value);
                DRow["StkQty"] = Convert.ToString(GridGrn.Rows[i].Cells[4].Value);
                DRow["ConQty"] = Convert.ToString(GridGrn.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GridGrn.Rows[i].Cells[6].Value);
                DRow["JobCardNo"] = Convert.ToString(GridGrn.Rows[i].Cells[7].Value);
                DRow["BinNo"] = Convert.ToString(GridGrn.Rows[i].Cells[8].Value);
                DRow["Remarks"] = Convert.ToString(GridGrn.Rows[i].Cells[9].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.PartStkReconInsert(TxtLocationCode.Text, TxtLocationCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text, TxtEntryDt.Text, txtAccYear.Text, IncNo.ToString(),
                TxtRemarks.Text, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.StrComputerName);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Part Stock Reconcilation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                GridGrn.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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
                        //TxtEntryDt.zText = FrmView.ListSubVar;
                        //GridGrn.CurrentRow.Cells[0].Value =FrmView.ListSubVar1;
                        //GridGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar2;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmView.ListSubVar;
                        TxtSItemName.Text = FrmView.ListSubVar1;
                        break;

                    case "JobCardNo":
                        txtsJobcardno.Text = FrmView.listvar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        GridGrn.Rows.Clear();
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "Item":
                        int RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridGrn, FrmView.listvar,FrmView.ListSubVar1 ,2, 7))
                            {
                                RowCount = GridGrn.RowCount;
                                GridGrn.Rows.Add();                                
                                GridGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GridGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GridGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                GridGrn.Rows[RowCount - 1].Cells[6].Value = "NOS";
                               // GridGrn.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar2;
                                GridGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GridGrn.Rows[RowCount - 1].Cells[5].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Item  & Jobcard Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridGrn, FrmView.listvar, FrmView.ListSubVar1, 2, 7))
                            //if (SW.SWGridCheckReaptedThree(GridGrn, FrmView.listvar, FrmView.ListSubVar1,FrmView.ListSubVar2, 2, 7,8))
                            {
                                GridGrn.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GridGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                GridGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GridGrn.CurrentRow.Cells[6].Value = "NOS";
                                //GridGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar2;
                                GridGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                GridGrn.CurrentRow.Cells[5].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This  Item Already Exist", SW.strCompanyName);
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Item":
                        string sql;
                        if (txtsJobcardno.Text != "")
                        {
                           // sql = "select a.*,b.CustomerPartNo from (select a.ItemCode,b.ItemName,a.JobCardNo,sum(a.Quantity) as Quantity From Tbl_PartStock a,viwItemAllDetails b where a.ItemCode=b.ItemCode  and a.Quantity>0 and a.JobCardNo  in (select c.JobcardNo from viwopenjobcardqty c where a.JobCardNo=c.JobCardNo and c.BalQty>0) and a.LocationCode='" + TxtLocationCode.Text + "' and  a.JobcardNo='" + txtsJobcardno.Text + "'  Group by a.ItemCode,b.ItemName,b.Uom,a.JobCardNo,a.BinNo) as a,ViwItemAllDetails b where a.ItemCode=b.ItemCode";
                            sql = "select a.*,b.CustomerPartNo from (select a.ItemCode,b.ItemName,a.JobCardNo,sum(a.Quantity) as Quantity From Tbl_PartStock a,viwItemAllDetails b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' and  a.JobcardNo='" + txtsJobcardno.Text + "'  Group by a.ItemCode,b.ItemName,b.Uom,a.JobCardNo) as a,ViwItemAllDetails b where a.ItemCode=b.ItemCode";
                        
                        }
                        else
                        {
                           // sql = "select a.*,b.CustomerPartNo from (select a.ItemCode,b.ItemName,a.JobCardNo,sum(a.Quantity) as Quantity From Tbl_PartStock a,viwItemAllDetails b where a.ItemCode=b.ItemCode  and a.Quantity>0 and a.JobCardNo in (select c.JobcardNo from viwopenjobcardqty c where a.JobCardNo=c.JobCardNo and c.BalQty>0) and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.ItemCode,b.ItemName,b.Uom,a.JobCardNo,a.BinNo) as a,ViwItemAllDetails b where a.ItemCode=b.ItemCode";
                            sql = "select a.*,b.CustomerPartNo from (select a.ItemCode,b.ItemName,a.JobCardNo,sum(a.Quantity) as Quantity From Tbl_PartStock a,viwItemAllDetails b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.ItemCode,b.ItemName,b.Uom,a.JobCardNo) as a,ViwItemAllDetails b where a.ItemCode=b.ItemCode";
                        
                        }

                        SW.SWComSearch(sql, "Item", "a.ItemCode", "b.ItemName", this, "Where", "Item Code", "Item Name", "Asc", "a.JobCardNo", "Jobcard No", "a.Quantity", "Quantity", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Jobcardno":
                        SW.SWComSearch("select a.SubAssJobCardNo,a.SubItemCode,b.ItemName,b.CustomerPArtNo from ViwJobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode  and  LocationCode='" + TxtLocationCode.Text + "' ", "JobCardNo", "a.SubAssJobCardNo", "a.SubItemCode", this, "where", "JobCard No", "Item Code", "Asc", "b.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;
                    
                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_PartStkReconHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_PartStkReconHd A,Tbl_PartStkRecon B where A.EntryNo=B.EntryNo and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and B.ItemCode = '" + TxtSItemCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_PartStkReconHd A,Tbl_PartStkRecon B where A.EntryNo=B.EntryNo and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SItem":
                        if (!string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            SW.SWComSearch("Select distinct A.MainGroupCode,A.ItemCode,B.ItemName from Tbl_PartStkRecon A,viwItemAllDetails B,Tbl_PartStkReconHd C where A.EntryNo=C.EntryNo and A.ItemCode = B.ItemCode and C.AccYear ='" + MdlAuto.StrAccYear + "' and C.LocationCode = '" + TxtSLocCode.Text + "' and C.EntryNo = '" + TxtSEntryNo.Text + "' and C.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.MainGroupCode", "A.ItemCode", this, "where", "MainGroup Code", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.MainGroupCode,A.ItemCode,B.ItemName from Tbl_PartStkRecon A,viwItemAllDetails B,Tbl_PartStkReconHd C where A.EntryNo=C.EntryNo and A.ItemCode = B.ItemCode and C.AccYear ='" + MdlAuto.StrAccYear + "' and C.LocationCode = '" + TxtSLocCode.Text + "' and C.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.MainGroupCode", "A.ItemCode", this, "where", "MainGroup Code", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridGrn, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridGrn.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridGrn);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridGrn.Rows.Insert(GridGrn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString(), MdlAuto.StrComputerName);
            }
        }
       
        private void frmMatOpen_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridGrn);
                SW.SWRowHeaderNo(GridGrn);
                SW.SWGridColor(GrdViwMatRecon);
                SW.SWRowHeaderNo(GrdViwMatRecon);
                SW.SetFunctionalrights("Stores", "Item Stock Reconcilation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                GridGrn.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0)
                {
                    lblh2.Visible = true;
                }
                if (GridGrn.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }

                lblRowIns.Visible = true;
                if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
                {
                    jobqty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0)
                {
                    lblh2.Visible = false;
                }
                if (GridGrn.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
                {
                    jobqty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmItemStkReConcilation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GridGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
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
                SW.SetFunctionalrights("Stores", "Part Stock Reconcilation");
                if (MdlAuto.StrAdd == "0")
                {
                    MessageBox.Show("Insert not allow", CompanyName);
                    return;
                }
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
                    if (SW.SWGridValidate(GridGrn))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            InsertData();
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
                    SW.SetFunctionalrights("Stores", "Part Stock Reconcilation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GridGrn.Rows.Clear();
                    StrAction = "Save";
                    //CodeGen();
                    GridGrn.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 2 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                    FrmV.Show(this);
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
                GridGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.PartStkRecon(EntryNo, "SelectDt", "", "", "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["TxtRemarks"].ToString();
                    for (int i = 0; i < row; i++)
                    {
                        GridGrn.Rows.Add();
                        GridGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["MainGroupCode"].ToString();
                        //GridGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["MainGroupName"].ToString();
                        GridGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GridGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        GridGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["StkQty"].ToString();
                        GridGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["ConQty"].ToString();
                        GridGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GridGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        //GridGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["BinNo"].ToString();
                        GridGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
           //GrdViwMatRecon.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.PartStkRecon(TxtSEntryNo.Text, "Fill", TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }

                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwMatRecon.Rows.Add();
                //    GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());//DS.Tables[0].Rows[i]["ItemName"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                //}
            
        }

        private void TpMatOpen_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpMatOpen.SelectedTab.Text == "View")
                {
                    //GrdViwMatRecon.Rows.Clear();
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
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        BtnSubmit.Enabled = true;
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {


                if (TxtSLocCode.Text != "")
                {

                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode is must");
                }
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


                        if (TxtSLocCode.Text != "")
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("LocationCode is must");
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

                    if (TxtSLocCode.Text != "")
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode is must");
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
                //GrdViwMatRecon.Rows.Clear();
                //if (TxtSEntryNo.Text != "")
                //{
                //    DataSet DS = new DataSet();
                //    DS = BL.ItemStkRecon(FrmView.listvar, "Select","","","","");
                //    int row = DS.Tables[0].Rows.Count;
                //    if (row > 0)
                //    {
                //        for (int i = 0; i < row; i++)
                //        {
                //            GrdViwMatRecon.Rows.Add();
                //            GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //            GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MainGroupCode"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //            GrdViwMatRecon.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                //        }
                //    }
                //}
              //  FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdViwMatRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "Part Stock Reconcilation");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[6].Value);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtAccYear.Text = sps[1];
                        TxtEntryDt.Text = Convert.ToDateTime(GrdViwMatRecon.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");                         
                        DisplayDtTable(Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value));
                        TpMatOpen.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TpMatOpen.Focus();
                        BtnSubmit.Enabled = false;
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

        private void GrdViwMatRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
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
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSEntryNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
            //FillGrid();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
            //FillGrid();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
                LblHp.Visible = false;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void FrmPartStkReConcilation_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Part Stock Reconcilation");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtEntryDt.Text != "")
            {
                SW.IsDate(TxtEntryDt.Text);
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }
        private void FillGrid1()
        {
            //GrdViwMatRecon.Rows.Clear();
            //DataSet DS = new DataSet();
            //DS = BL.PartStkRecon("", "ShowAll", MdlAuto.StrAccYear, "", "", "");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwMatRecon.Rows.Add();
                //    GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());//DS.Tables[0].Rows[i]["ItemName"].ToString();
                //    GrdViwMatRecon.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                //}
            //}
             DataSet DS = new DataSet();
            DS = BL.PartStkRecon("", "ShowAll", MdlAuto.StrAccYear, "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }

        }


        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtSLocCode.Text != "")
            {
                FillGrid();
            }

            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSEntryNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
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

        private void txtsJobcardno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void txtsJobcardno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Jobcardno");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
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

        private void txtsJobcardno_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Jobcardno");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PartRecon");
                    FrmV.Show(this);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            txtsJobcardno.Text = "";

        }
        public void jobqty()
        {
            for (int i = 0; i <= GridGrn.Rows.Count - 1; i++)
            {
                if (Convert.ToString(Convert.ToString(GridGrn.Rows[i].Cells[2].Value)) != "")
                {
                    string a = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GridGrn.Rows[i].Cells[2].Value));
                   // string balqty = SW.SWGet_NameTwo("BalQty", "viwopenjobcardqty", "JobCardNo", Convert.ToString(GridGrn.Rows[i].Cells[7].Value), "ItemCode", a);
                    double baljobqty = Convert.ToDouble(GridGrn.Rows[i].Cells[4].Value);                   
                    //double baljobqty = balqty == "" ? 0.00 : Convert.ToDouble(balqty);
                    if (Convert.ToDouble(GridGrn.Rows[i].Cells[5].Value) > 0)
                    {
                        if (baljobqty < Convert.ToDouble(GridGrn.Rows[i].Cells[5].Value))
                        {
                            MessageBox.Show(" JobCard Stock Qty is " + baljobqty + "", SW.strCompanyName);
                            GridGrn.Rows[i].Cells[5].Value = 0.00;

                        }
                    }
                }
            }
        }

        private void GridGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
            {
                jobqty();
            }
        }

        private void GridGrn_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            if (GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 5)
            {
                jobqty();
            }
        }
    }
}