using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class frmScRecon : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        OleDbDataAdapter da;
        DataSet ds;
        String StrAction, ErrorResult;
        int IncNo;
        String VntGrnNo;

        SqlCommand cmd;
        SqlDataAdapter sda;         
        SqlTransaction Transaction;

        public frmScRecon()
        {
            InitializeComponent();
        }        

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_ScRecon", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            txtEntryNo.Text = "SR" + Convert.ToString(string.Format("{0:D5}", IncNo));
            TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        private void CodeGenNew()
        {
            IncNo = SW.SWGetMaxCode("Tbl_ScRecon", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            txtEntryNo.Text = "SR" + Convert.ToString(string.Format("{0:D5}", IncNo));
        }

        private void FillGrid()
        {
            //GrdViwSubconStockRecon.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectSubContractorRecon(TxtSEntryNo.Text , "Fill", MdlAuto.StrAccYear, TxtSLocCode .Text ,TxtFrom .Text  ,TxtTo .Text );
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwSubconStockRecon.AutoGenerateColumns = false;
                GrdViwSubconStockRecon.DataSource = DS.Tables[0];
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwSubconStockRecon.Rows.Add();
                //    GrdViwSubconStockRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwSubconStockRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwSubconStockRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ScCode"].ToString();
                //    GrdViwSubconStockRecon.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "ViwAllVendors", "CustomerCode", DS.Tables[0].Rows[i]["ScCode"].ToString());
                //}
            }
            else
            {
                GrdViwSubconStockRecon.AutoGenerateColumns = false;
                GrdViwSubconStockRecon.DataSource = DS.Tables[0];
                GrdViwSubconStockRecon.Refresh();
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
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("DcNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));           
            DtData.Columns.Add(new DataColumn("StkQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(txtEntryNo.Text);
                DRow["ScCode"] = Convert.ToString(TxtScCode.Text);
                //DRow["ScName"] = Convert.ToString(TxtScName.Text);
                DRow["DcNo"] = Convert.ToString(GridGrn.Rows[i].Cells[0].Value);
                DRow["MainGroupCode"] = Convert.ToString(GridGrn.Rows[i].Cells[2].Value);
                DRow["SubGroupCode"] = Convert.ToString(GridGrn.Rows[i].Cells[3].Value);
                DRow["JobCardNo"] = Convert.ToString(GridGrn.Rows[i].Cells[1].Value);
                DRow["ItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[4].Value);
               // DRow["MaterialName"] = Convert.ToString(GridGrn.Rows[i].Cells[5].Value);
                DRow["StkQty"] = Convert.ToString(GridGrn.Rows[i].Cells[6].Value);
                DRow["ConQty"] = Convert.ToString(GridGrn.Rows[i].Cells[7].Value);
                DRow["Uom"] = Convert.ToString(GridGrn.Rows[i].Cells[8].Value);
                DRow["Remarks"] = Convert.ToString(GridGrn.Rows[i].Cells[9].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.GetScRecon(TxtLocationCode.Text, TxtScCode.Text, TxtLocationCode.Text+txtEntryNo.Text + '/' + txtAccYear.Text, TxtEntryDt.Text, txtAccYear.Text, IncNo.ToString(),
            DtAllocate, SWOT_MFG.MdlAuto.StrUserName,TxtReason.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // CodeGen();
                GridGrn.Focus();
                BtnSubmit.Visible = true;
                BtnSubmit.Enabled = true;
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
                    case "ScRecon":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    case "SubCon":
                        TxtScCode.Text = FrmView.listvar;
                        TxtScName.Text = FrmView.ListSubVar;
                        break;
                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        GridGrn.Rows.Clear();
                        CodeGen();
                        break;

                    case "Item":
                        int RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridGrn, FrmView.listvar, FrmView.ListSubVar1, 0, 4))
                            {
                                RowCount = GridGrn.RowCount;
                                GridGrn.Rows.Add();
                                GridGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;                               
                                GridGrn.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("MainGroup", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("SubGroup", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GridGrn.Rows[RowCount - 1].Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GridGrn.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GridGrn.Rows[RowCount - 1].Cells[7].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[7];
                            }
                            else
                            {
                                MessageBox.Show("This  Material Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridGrn, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                //RowCount = GridGrn.RowCount;
                                //GridGrn.Rows.Add();
                                GridGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;                              
                                GridGrn.CurrentRow.Cells[2].Value = SW.SWGet_Name("MainGroup", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.CurrentRow.Cells[3].Value = SW.SWGet_Name("SubGroup", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GridGrn.CurrentRow.Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", FrmView.ListSubVar1);
                                GridGrn.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                GridGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar3;
                                GridGrn.CurrentRow.Cells[7].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[7];
                            }
                            else
                            {
                                MessageBox.Show("This  Material Already Exist", SW.strCompanyName);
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
                    case "ScRecon":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_ScRecon where AccYear='" + MdlAuto.StrAccYear + "' and EntryDate between convert (datetime,'" + TxtFrom.Text + "',103) and convert(datetime,'" + TxtTo.Text + "',103) and LocationCode = '"+TxtSLocCode .Text  +"' ", "ScRecon", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        SW.SWComSearch("select DcNo,JobCardNo,a.ItemCode,Quantity,a.Uom,B.CustomerPartNo From ViwScRecon a,ViwItemAlldetails b where a.ItemCode=b.Itemcode and a.ScCode='" + TxtScCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "' ", "Item", "Dcno", "JobCardNo", this, "Where", "Dc No", "Jobcard No", "Asc", "a.ItemCode", "Item Code", "Quantity", "Quantity ", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        break;
                    case "SubCon":
                        SW.SWComSearch("select Distinct ScCode,CustomerName from Tbl_ScStock a,ViwAllVendors b where a.ScCode=b.CustomerCode and a.LocationCode='" + TxtLocationCode.Text + "' ", "SubCon", "ScCode", "CustomerName", this, "Where", "SubCont Code", "SubCont Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_ScRecon A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            e.Handled = true;
                            SW.SWDate(keyascii, TxtEntryDt);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            //if ((StrAction == "View")&& e.KeyCode!=Keys.Escape)
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("MaterialRecon");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //}
            //e.Handled = true; 
        }

        private void txtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            //if (StrAction == "View")
            //{
            //    Callsearch("MaterialRecon");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScRecon");
            //    FrmV.Show(this);
            //}
        }

        public void DisplayDtTable(string EntryNo)
        {
            try
            {
                GridGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectSubContractorRecon(EntryNo, "SelectDt","","","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Tables[0].Rows[0]["LocationCode"].ToString());
                    TxtScCode.Text = DS.Tables[0].Rows[0]["ScCode"].ToString();
                    TxtScName.Text = SW.SWGet_Name("CustomerName", "ViwAllVendors", "CustomerCode", DS.Tables[0].Rows[0]["ScCode"].ToString());
                    TxtReason.Text = DS.Tables[0].Rows[0]["Reason"].ToString();
                    for (int i = 0; i < row; i++)
                    {
                        GridGrn.Rows.Add();
                        GridGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["DcNo"].ToString();
                        GridGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GridGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["MainGroupCode"].ToString();
                        GridGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubGroupCode"].ToString();
                        GridGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GridGrn.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        GridGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["StkQty"].ToString();
                        GridGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ConQty"].ToString();
                        GridGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GridGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();                       
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GridGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                try
                {
                    if (TxtScCode.Text != "")
                    {
                        if (GridGrn.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("SubContractor Code Should Not be Empty  ", SW.strCompanyName);
                    }
                  
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void GridGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {                  
                    int keyCode = (int)Keys.F1;
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GridGrn, 0, 13);
                    }
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtScCode.Text != "")
                        {
                            if (GridGrn.CurrentCell.ColumnIndex == 0)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("SubContractor Code Should Not be Empty  ", SW.strCompanyName);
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());  
            }                        
        }

        private void frmMatOpen_KeyPress(object sender, KeyPressEventArgs e)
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

        private void frmMatOpen_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridGrn);
                SW.SWRowHeaderNo(GridGrn);
                SW.SWGridColor(GrdViwSubconStockRecon);
                SW.SWRowHeaderNo(GrdViwSubconStockRecon);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // CodeGen();
                GridGrn.Focus();
                GridGrn.CurrentRow.Cells[7].Value = 0.00;
               
                FillGrid1();
                BtnSubmit.Visible = true;
                BtnSubmit.Enabled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "View")
                {
                    SW.VisibleF1Hlp(lbls1, lblhelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void txtEntryNo_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        } 
       
        private void GridGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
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
            }                    
        }

        private void GridGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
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
            //if (GridGrn.CurrentRow.Cells["Recon Qty"].Value > GridGrn.CurrentRow.Cells["Stock Qty"].Value)
            //{
            //    MessageBox.Show("Recon Qty should not be greater than Stock Qty");
            //}
            if (GridGrn.CurrentCell.ColumnIndex == 7)
            {
                for (int i = 0; i < GridGrn.RowCount - 1; i++)
                {
                    Double StockQty = Convert.ToDouble(GridGrn.Rows[i].Cells[6].Value);
                    Double ReconQty = Convert.ToDouble(GridGrn.Rows[i].Cells[7].Value);
                    if (ReconQty > StockQty)
                    {
                        MessageBox.Show("Recon Qty shouldnot be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GridGrn.Rows[i].Cells[7].Value = "";
                    }

                }
            }
            
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDt_Enter(object sender, EventArgs e)
        {
            if (StrAction != "View")
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
        }

        private void TxtEntryDt_Leave(object sender, EventArgs e)
        {
            lbldate.Visible = false;
            if (TxtEntryDt.Text != "")
            {
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
                if (TxtEntryDt.Text.Length < 10)
                {
                    SW.IsDate(TxtEntryDt.Text);
                    TxtEntryDt.Clear();
                }
            }
        }

        private void txtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "View") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MaterialRecon");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }   
   
        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GridGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridGrn);
        }

        private void frmMatOpen_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDt_Validated(object sender, EventArgs e)
        {
            if (TxtEntryDt.Text != "")
            {
                SW.IsDate(TxtEntryDt.Text);
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }

        private void Dtp1_Validated(object sender, EventArgs e)
        {
            if (TxtEntryDt.Text != "")
            {
                SW.IsDate(TxtEntryDt.Text);
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }

        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        protected override void WndProc(ref Message message)
        {
            switch (message.Msg)
            {
                case WM_SYSCOMMAND:
                    int command = message.WParam.ToInt32() & 0xfff0;
                    if (command == SC_MOVE)
                    return;
                    break;
            }
            base.WndProc(ref message);
        }
   
        private void TxtScCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubCon");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Enter the Location");
                }
            }
        }

        private void TxtScCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("SubCon");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Enter the Location");
                }
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
         {
            try
            {
                SW.SetFunctionalrights("Stores", "SubContractor Reconcilation");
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GridGrn.Rows.Clear();
                    StrAction = "Save";
                    CodeGen();
                    GridGrn.Focus();
                    BtnSubmit.Visible = true;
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


                if (TxtSLocCode.Text != "")
                {
                Callsearch("ScRecon");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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
                            Callsearch("ScRecon");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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
                    if (TxtSLocCode .Text !="")
                    {
                    Callsearch("ScRecon");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
        //    try
        //    {
        //        GrdViwSubconStockRecon.Rows.Clear();
        //        if (TxtSEntryNo.Text != "")
        //        {
        //            DataSet DS = new DataSet();
        //            DS = BL.SelectSubContractorRecon(FrmView.listvar, "Select","","","","");
        //            int row = DS.Tables[0].Rows.Count;
        //            if (row > 0)
        //            {
        //                for (int i = 0; i < row; i++)
        //                {
        //                    GrdViwSubconStockRecon.Rows.Add();
        //                    GrdViwSubconStockRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
        //                    GrdViwSubconStockRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void GrdViwSubconStockRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdViwSubconStockRecon.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdViwSubconStockRecon.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdViwSubconStockRecon.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdViwSubconStockRecon.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtEntryNo.Text = sps[0];
                        txtAccYear.Text = sps[1];
                        TxtEntryDt.Text = Convert.ToDateTime(GrdViwSubconStockRecon.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayDtTable(Convert.ToString(GrdViwSubconStockRecon.CurrentRow.Cells[0].Value));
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

        private void TpMatOpen_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpMatOpen.SelectedTab.Text == "View")
                {
                    //GrdViwSubconStockRecon.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = false;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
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
        private void FillGrid1()
        {
            //GrdViwSubconStockRecon.Rows.Clear();
            //DataSet DS = new DataSet();
            //DS = BL.SelectSubContractorRecon("", "ShowAll", MdlAuto.StrAccYear, "","","");
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
                //for (int i = 0; i < row; i++)
                //{
                //    GrdViwSubconStockRecon.Rows.Add();
                //    GrdViwSubconStockRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                //    GrdViwSubconStockRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //    GrdViwSubconStockRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ScCode"].ToString();
                //    GrdViwSubconStockRecon.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerName", "ViwAllVendors", "CustomerCode", DS.Tables[0].Rows[i]["ScCode"].ToString());
                //}
            //}
             DataSet DS = new DataSet();
            DS = BL.SelectSubContractorRecon("", "ShowAll", MdlAuto.StrAccYear, "","","");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwSubconStockRecon.AutoGenerateColumns = false;
                GrdViwSubconStockRecon.DataSource = DS.Tables[0];
            }
            else
            {
                GrdViwSubconStockRecon.AutoGenerateColumns = false;
                GrdViwSubconStockRecon.DataSource = DS.Tables[0];
                GrdViwSubconStockRecon.Refresh();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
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

        private void GrdViwSubconStockRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdViwSubconStockRecon);
        }

        private void GrdViwSubconStockRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdViwSubconStockRecon);
        }

        private void TxtScCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubCon");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                        FrmV.Show(this);
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Enter the Location");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScCode_Enter(object sender, EventArgs e)
        {
            try
            {
                label3.Visible = true;
                lblhelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label3.Visible = false;
                lblhelp.Visible = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                    FrmV.Show(this);
                    CodeGen();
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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

        private void GridGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void TxtSLocCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

    

        private void button2_Click_1(object sender, EventArgs e)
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
                TxtSEntryNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
               FillGrid1();
              //  GrdViwSubconStockRecon.Rows.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCRecon");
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

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
          //  FillGrid();
        }

        private void GridGrn_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GridGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GridGrn.CurrentCell.ColumnIndex == 7)
            {
                for (int i = 0; i < GridGrn.RowCount - 1; i++)
                {
                    Double StockQty = Convert.ToDouble(GridGrn.Rows[i].Cells[6].Value);
                    Double ReconQty = Convert.ToDouble(GridGrn.Rows[i].Cells[7].Value);
                    if (ReconQty > StockQty)
                    {
                        MessageBox.Show("Recon Qty shouldnot be greater than Stock Qty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GridGrn.Rows[i].Cells[7].Value = "";
                    }

                }
            }
        }    
    }
}
