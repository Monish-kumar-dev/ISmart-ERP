using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmRnDSupSch : Form
    {
        SWOTCommon SW = new SWOTCommon();        
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();     

        public FrmRnDSupSch()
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
            if (BtnSubmit.Text == "&Submit" && !string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_RnDSupplierScheduleHd", "IncNo", "LocationCode", "Accountyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSchNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtSchDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtSchAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());               
                TxtSupCode.Focus();
                TxtYr.Text = Convert.ToString(DateTime.Now.Year);
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {                
                switch (_strOpt)
                {
                    case "RnDSupSch":
                        String Query = "";
                        Query = "select distinct A.ScheduleNo,A.ScheduleDate,A.SupplierCode,C.PartyName,B.ItemCode,D.ItemName from Tbl_RnDSupplierScheduleHd A,Tbl_RnDSupplierScheduleDt B,Tbl_VendorHd C,Tbl_ItemHd D where A.ScheduleNo=B.ScheduleNo and A.SupplierCode = C.PartyCode and B.ItemCode = D.ItemCode and A.AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(Query, "RnDSupSch", "A.ScheduleNo", "A.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "A.SupplierCode", "Supplier Code", "C.PartyName", "Supplier Name", "B.ItemCode", "Item Code", "D.ItemName", "Item Name", "", "", "", 0, "");
                        break;
                    case "Supplier":
                        SW.SWComSearch("select distinct a.SupplierCode,b.PartyName from ViwRnDSupSchPnd a,Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.LocationCode ='" + TxtLocationCode.Text + "'", "Supplier", "a.SupplierCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PONO":
                        SW.SWComSearch("select distinct PoNo,PODate from ViwRnDSupSchPnd where SupplierCode='" + TxtSupCode.Text + "' and LocationCode ='" + TxtLocationCode.Text + "'", "PONO", "PoNo", "PODate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "RnDSupSch":                      
                        TxtSSchNo.Text = FrmView.listvar;
                        break;

                    case "Supplier":
                        TxtSupCode.Text = FrmView.listvar;
                        TxtSupName.Text = FrmView.ListSubVar;
                        TxtPONo.Focus();
                        break;

                    case "PONO":                       
                        TxtPONo.Text = FrmView.listvar;
                        TxtPODt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        DataTable DT = BL.RnDSupSchselect("PODt", FrmView.listvar);
                        FlexGridSupSch.Rows.Count = 1;
                        if (DT.Rows.Count > 0)
                        {
                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GridSupSch.Rows.Add();
                                //GridSupSch.Rows[i].Cells[0].Value = DT.Rows[i]["PurIndNo"].ToString();
                                //GridSupSch.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["PurIndDate"]).ToString("dd/MM/yyyy");
                                GridSupSch.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                                GridSupSch.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                                GridSupSch.Rows[i].Cells[4].Value = DT.Rows[i]["Qty"].ToString();
                                GridSupSch.Rows[i].Cells[7].Value = DT.Rows[i]["UOM"].ToString();
                                GridSupSch.Rows[i].Cells[5].Selected = true;
                                GridSupSch.CurrentCell = GridSupSch.Rows[i].Cells[5];
                                //FlexGridSupSch.Rows.Add();
                                //FlexGridSupSch[i, 1] = DT.Rows[i-1]["PurIndNo"].ToString();
                                //FlexGridSupSch[i, 2] = Convert.ToDateTime(DT.Rows[i-1]["PurIndDate"]).ToString("dd/MM/yyyy");
                                //FlexGridSupSch[i, 3] = DT.Rows[i-1]["ItemCode"].ToString();
                                //FlexGridSupSch[i, 4] = DT.Rows[i-1]["ItemName"].ToString();
                                //FlexGridSupSch[i, 5] = DT.Rows[i-1]["Qty"].ToString();
                                //FlexGridSupSch[i, 7] = DT.Rows[i-1]["UOM"].ToString();
                                //FlexGridSupSch[i, 6] = true;
                            }
                        }
                        SW.SWRowHeaderNoComp(FlexGridSupSch);
                        Cmbmonth.Focus();
                        break;

                    case "PONODt":
                        int RowCount = GridSupSch.RowCount;
                        if ((GridSupSch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridSupSch, FrmView.listvar, 0))
                            {
                                RowCount = GridSupSch.RowCount;
                                GridSupSch.Rows.Add();
                                GridSupSch.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridSupSch.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GridSupSch.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GridSupSch.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GridSupSch.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                GridSupSch.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar4;
                                GridSupSch.Rows[RowCount - 1].Cells[5].Selected = true;
                                GridSupSch.CurrentCell = GridSupSch.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Group Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridSupSch, FrmView.listvar, 0))
                            {                                
                                GridSupSch.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridSupSch.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GridSupSch.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GridSupSch.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                GridSupSch.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                                GridSupSch.CurrentRow.Cells[7].Value = FrmView.ListSubVar4;
                                GridSupSch.CurrentRow.Cells[5].Selected = true;
                                GridSupSch.CurrentCell = GridSupSch.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Group Code Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtSupCode.Focus();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string SchNo)
        {
            try
            {
                DataTable DT = BL.RnDSupSchselect("SelectDt", SchNo);
                FlexGridSupSch.Rows.Count = 1;
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridSupSch.Rows.Add();
                        //GridSupSch.Rows[i].Cells[0].Value = DT.Rows[i]["PurIndNo"].ToString();
                        //GridSupSch.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["PurIndDate"]).ToString("dd/MM/yyyy");
                        GridSupSch.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                        GridSupSch.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        GridSupSch.Rows[i].Cells[4].Value = DT.Rows[i]["POQty"].ToString();
                        GridSupSch.Rows[i].Cells[5].Value = DT.Rows[i]["ScheduleQty"].ToString();
                        GridSupSch.Rows[i].Cells[7].Value = DT.Rows[i]["UOM"].ToString();
                        GridSupSch.Rows[i].Cells[8].Value = DT.Rows[i]["Remarks"].ToString();

                        //FlexGridSupSch.Rows.Add();
                        //FlexGridSupSch[i,1] = DT.Rows[i-1]["PurIndNo"].ToString();
                        //FlexGridSupSch[i,2] = DT.Rows[i-1]["PurIndDate"].ToString();
                        //FlexGridSupSch[i,3] = DT.Rows[i-1]["ItemCode"].ToString();
                        //FlexGridSupSch[i,4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i-1]["ItemCode"].ToString());
                        //FlexGridSupSch[i,5] = DT.Rows[i-1]["POQty"].ToString();
                        //FlexGridSupSch[i,6] = DT.Rows[i-1]["ScheduleQty"].ToString();
                        //FlexGridSupSch[i,7] = DT.Rows[i-1]["UOM"].ToString();
                        //FlexGridSupSch[i,8] = DT.Rows[i-1]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string SchNo)
        {
            try
            {
                DataTable DT = BL.RnDSupSchselect("SelectHd", SchNo);
                if (DT.Rows.Count>0)
                {
                    if (Convert.ToString(DT.Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDt.Text = "";
                    }
                    else
                    {
                        TxtSchDt.Text = Convert.ToDateTime(DT.Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtSupCode.Text = DT.Rows[0]["SupplierCode"].ToString();
                    TxtSupName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SupplierCode"].ToString());
                    TxtPONo.Text = DT.Rows[0]["PONO"].ToString();
                    if (Convert.ToString(DT.Rows[0]["PODate"]) == "")
                    {
                        TxtPODt.Text = "";
                    }
                    else
                    {
                        TxtPODt.Text = Convert.ToDateTime(DT.Rows[0]["PODate"]).ToString("dd/MM/yyyy");
                    }
                    Cmbmonth.Text = DT.Rows[0]["ScheduleMonth"].ToString();
                    TxtYr.Text = DT.Rows[0]["ScheduleYear"].ToString();
                    TxtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();            
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtSchNo.Text + '/' + TxtSchAcc.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("POQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GridSupSch.RowCount - 1; i++)           
            {
                DRow = DtData.NewRow();
                DRow["ScheduleNo"] = Convert.ToString(com);
                //DRow["PurIndNo"] = Convert.ToString(GridSupSch.Rows[i].Cells[0].Value);
                //DRow["PurIndDate"] = Convert.ToString(GridSupSch.Rows[i].Cells[1].Value);
                DRow["ItemCode"] = Convert.ToString(GridSupSch.Rows[i].Cells[2].Value);
                DRow["POQty"] = Convert.ToDouble(GridSupSch.Rows[i].Cells[4].Value);
                DRow["ScheduleQty"] = Convert.ToDouble(GridSupSch.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GridSupSch.Rows[i].Cells[7].Value);
                DRow["Remarks"] = Convert.ToString(GridSupSch.Rows[i].Cells[8].Value);

                //DRow["PurIndNo"] = Convert.ToString(FlexGridSupSch[i,1]);
                //DRow["PurIndDate"] = Convert.ToString(FlexGridSupSch[i,2]);
                //DRow["ItemCode"] = Convert.ToString(FlexGridSupSch[i,3]);
                //DRow["POQty"] = Convert.ToDouble(FlexGridSupSch[i,5]);
                //DRow["ScheduleQty"] = Convert.ToDouble(FlexGridSupSch[i,6]);
                //DRow["UOM"] = Convert.ToString(FlexGridSupSch[i,7]);
                //DRow["Remarks"] = Convert.ToString(FlexGridSupSch[i,8]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                DtAllocate1 = DtData1;
            }
            DtAllocate1 = DtData1;

            DtInsert = BL.RnDSupSchHd(com.ToString(), TxtSchAcc.Text, TxtSchDt.Text, TxtSupCode.Text, TxtPONo.Text, TxtPODt.Text, Cmbmonth.Text, TxtYr.Text, TxtRemarks.Text,
                TxtSchNo.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1,TxtLocationCode.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);          
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();         
                GrdSchDt.Rows.Clear();
                GridSupSch.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void DisplayInner(string FlagType,String SchNo)
        {
            try
            {
                string com = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text;
                DtData1 = BL.RnDSupSchselect(FlagType, SchNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void FrmRnDSupSch_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWDatePicker(this);
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GridSupSch);
                SW.SWGridColor(GrdSchDt);
                SW.SWGridColor(GrdSSuppSch);
                SW.SWRowHeaderNo(GridSupSch);
                SW.SWRowHeaderNo(GrdSchDt);
                SW.SWRowHeaderNo(GrdSSuppSch);
                SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                GridSupSch.Enabled = true;
                SW.SWFormButtonStatus(this, "");

                DtData1.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                SW.SWRowHeaderNoComp(FlexGridSupSch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSSuppSch.Rows.Clear();
            DataTable DTFill = BL.RnDSupSchselect("FillGrid", "");
            if (DTFill.Rows.Count > 0)
            {
                for (int i = 0; i < DTFill.Rows.Count; i++)
                {
                    GrdSSuppSch.Rows.Add();
                    GrdSSuppSch.Rows[i].Cells[0].Value = DTFill.Rows[i]["ScheduleNo"].ToString();
                    GrdSSuppSch.Rows[i].Cells[1].Value = DTFill.Rows[i]["SupplierCode"].ToString();
                    GrdSSuppSch.Rows[i].Cells[2].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DTFill.Rows[i]["SupplierCode"].ToString());
                    GrdSSuppSch.Rows[i].Cells[5].Value = DTFill.Rows[i]["LocationCode"].ToString();
                }
            }
        }

        private void txtSupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void GridSupSch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridSupSch, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    InnerDataDelF2(DtData1, TxtPONo.Text, Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value));
                    SW.STRowDelete(GridSupSch);
                }
                SW.SWRowHeaderNo(GridSupSch);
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
                TxtSchDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtPODt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void txtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void TxtSchDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSchDt);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPONO_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PONO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void txtPODt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtPODt);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Cmbmonth_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtYr_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtYr.Text), e);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSupCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls1, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSupCode_Leave(object sender, EventArgs e)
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

        private void ChkQty()
        {
            if (GridSupSch.CurrentCell.ColumnIndex == 6)
            {
                Double _Po, _Qty;
                _Po = Convert.ToDouble(GridSupSch.CurrentRow.Cells[4].Value);
                _Qty = Convert.ToDouble(GridSupSch.CurrentRow.Cells[5].Value);
                if (_Po != 0)
                {
                    if (_Po < _Qty)
                    {
                        MessageBox.Show("Schedule Qty should not be greater than PO Qty", SW.strCompanyName);
                        GridSupSch.CurrentRow.Cells[5].Value = 0.00;
                    }
                }
            }
        }

        private void GridSupSch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridSupSch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                ChkQty();

                if (Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value) == "")
                {
                    GridSupSch.CurrentRow.Cells[5].ReadOnly = true;
                    GridSupSch.CurrentRow.Cells[8].ReadOnly = true;
                }
                else
                {
                    GridSupSch.CurrentRow.Cells[5].ReadOnly = false;
                    GridSupSch.CurrentRow.Cells[8].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSchNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_RnDSupplierScheduleHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text) == false)
                        {
                            TxtSchNo.Text = "";
                            TxtSchNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupSch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridSupSch.CurrentCell.ColumnIndex == 6)
                {
                    TxtInnMatName.Text = Convert.ToString(GridSupSch.CurrentRow.Cells[3].Value);
                    TxtInnMatCode.Text = Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value);
                    txtschqty.Text = Convert.ToString(GridSupSch.CurrentRow.Cells[5].Value);
                    //GrpInnSchedule.Width = 580;
                    //GrpInnSchedule.Height = 300;i
                    //GrpInnSchedule.Left = (this.Width / 2) - (GrpInnSchedule.Width / 2);
                    GridSupSch.Visible = false;
                    GrdSchDt.Visible = true;
                    GrpInnSchedule.Visible = true;
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    InnerTotal();
                    Visiblefalse();
                    groupBox1.Visible = false;
                    groupBox2.Visible = false;
                    groupBox3.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData1);              
                for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["ScheduleNo"] = TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text;
                    DRow1["PoNo"] = TxtPONo.Text;
                    DRow1["ItemCode"] = Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value);
                    if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) != "")
                    {
                        DRow1["ScheduleDate"] = (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value).ToString()).Substring(0, 10);
                    }
                    else
                    {
                        DRow1["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                    }
                    DRow1["ScheduleQty"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                    DRow1["SINO"] = Convert.ToInt16(i + 1);
                    DRow1["RowNo"] = Convert.ToInt16(GridSupSch.CurrentCell.RowIndex+1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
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
                string VntSchNo;
                VntSchNo = TxtLocationCode.Text + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PoNo = TxtPONo.Text;
                        string ItemCode = Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value);
                        if ((DtData1.Rows[j - 1]["ScheduleNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["PoNo"].ToString() == PoNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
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

        private void InnerDataDelF2(DataTable DT1, String PoNo,String ItemCode)
        {
            try
            {
                string VntSchNo = TxtLocationCode.Text + Convert.ToString(TxtSchNo.Text) + "/" + Convert.ToString(TxtSchAcc.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["ScheduleNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["PoNo"].ToString() == PoNo & DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))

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

        private void btnOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdSchDt))
                {
                    Double _Amount, _GridAmount, _TotAmt;
                    _TotAmt = 0;
                    for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                    {
                        _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                        GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                        _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                        _TotAmt = _TotAmt + _GridAmount;
                        Txttotal.Text = _TotAmt.ToString();
                    }
                    double qty = Convert.ToDouble(GridSupSch.CurrentRow.Cells[5].Value);
                    double count = 0.0;
                    double a = 0.0;
                    for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Schedule Date should not be empty Row No::" + (i + 1), SW.strCompanyName);
                            goto Skip;
                        }
                        else
                        {
                            count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                            a = a + count;
                        }
                    }
                    for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                    {
                        String Month1;
                        Month1 = Cmbmonth.Text;
                        String Month2;
                        Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                        if (Month2 != Month1)
                        {
                            MessageBox.Show("Schedule Month:" + Month1, SW.strCompanyName);
                            return;
                        }                       
                    }
                    if (qty == a)
                    {
                        DataTable_Read();
                        Visibletrue();
                        groupBox1.Visible = true;
                        groupBox2.Visible = true;
                        groupBox3.Visible = true;
                        GrpInnSchedule.Visible = false;
                        GridSupSch.Visible = true;
                        GrdSchDt.Visible = false;
                        LblHelp.Visible = false;
                        LblDate.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }                    
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void btnCancle_Click(object sender, EventArgs e)
        {
            try
            {
                GridSupSch.Visible = true;
                GrpInnSchedule.Visible = false;
                GrdSchDt.Visible = false;
                Visibletrue();
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                LblHelp.Visible = false;
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdSchDt.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;                      
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text.Trim()) & (DtData1.Rows[inti]["PoNo"].ToString() == TxtPONo.Text) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value)))
                            {
                                GrdSchDt.Rows.Add();
                                GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ScheduleQty"].ToString();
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

        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {            
            try
            {
                int keyCode = (int)Keys.F2;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSchDt.Rows.Count > 0)
                    {
                        String PoNo,ItemCode;
                        PoNo = TxtPONo.Text;
                        ItemCode = Convert.ToString(GridSupSch.CurrentRow.Cells[2].Value);
                        InnerDataDelF2(DtData1, PoNo, ItemCode);
                        SW.STRowDelete(GrdSchDt);
                    }
                }
                SW.SWRowHeaderNo(GrdSchDt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerTotal()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                Txttotal.Text = _TotAmt.ToString();
            }
        }

        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
                {
                    InnerTotal();
                }
                if (GrdSchDt.RowCount > 1)
                {
                    LblInnDelRow.Visible = true;
                }
                else
                {
                    LblInnDelRow.Visible = false;
                }
                if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                {
                    GrdSchDt.CurrentRow.Cells[0].ReadOnly = false;
                    GrdSchDt.CurrentRow.Cells[1].ReadOnly = false;
                }
                else
                {                   
                    GrdSchDt.CurrentRow.Cells[1].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }                          
        }

        private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
                {
                    InnerTotal();
                    if (GrdSchDt.RowCount > 1)
                    {
                        LblInnDelRow.Visible = true;
                    }
                    else
                    {
                        LblInnDelRow.Visible = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupSch_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridSupSch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                ChkQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSchDt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtSchDt.Text.Length < 10)
                {
                    SW.IsDate(TxtSchDt.Text);
                    TxtSchDt.Clear();
                    TxtSchDt.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPODt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPODt_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtPODt.Text.Length < 10)
                {
                    SW.IsDate(TxtPODt.Text);
                    TxtPODt.Clear();
                    TxtPODt.Focus();
                }
                else if (TxtPODt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPODt.Text), "Schedule Date") == false)
                    {
                        TxtPODt.Text = "";
                        TxtPODt.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDSupSch_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtSupName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtPONO_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PONO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPONO_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls2, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPONO_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PONO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void txtPONO_Leave(object sender, EventArgs e)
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

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GridSupSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GridSupSch.Rows[i].Cells[5].Value) > 0)
                    {
                        ItemCode = Convert.ToString(GridSupSch.Rows[i].Cells[2].Value);
                        Schqty = Convert.ToDouble(GridSupSch.Rows[i].Cells[5].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ScheduleNo"].ToString() == TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ScheduleQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Schedule Quantity and Inner Quantity in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void Cmbmonth_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSchAcc_KeyDown(object sender, KeyEventArgs e)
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

        private void txtSchAcc_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtSupName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnMatCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnMatCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtInnMatName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtInnMatName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtschqty_KeyDown(object sender, KeyEventArgs e)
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

        private void txtschqty_KeyPress(object sender, KeyPressEventArgs e)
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

        private void Txttotal_KeyDown(object sender, KeyEventArgs e)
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

        private void Txttotal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GridSupSch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupSch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSchDt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDSupSch_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPODt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Purchase Order Date", Convert.ToDateTime(TxtSchDt.Text), Convert.ToDateTime(TxtPODt.Text), "Schedule Date") == false)
                    {
                        TxtPODt.Text = "";
                        TxtPODt.Focus();
                    }
                }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_RnDSupplierScheduleHd", "ScheduleNo", TxtLocationCode.Text + TxtSchNo.Text + "/" + TxtSchAcc.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                Cmbmonth.Enabled = true;
                GridSupSch.Enabled = true;
                TxtSupCode.Focus();                        
                for (int i = 0; i < GridSupSch.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GridSupSch.Rows[i].Cells[4].Value) > 0)
                    {
                        GridSupSch.Tag = "OOSSONOSO";
                    }
                    else
                    {
                        GridSupSch.Tag = "OOSSOOOSO";
                    }
                }
                if (TxtSchNo.Text == "")
                {
                    MessageBox.Show("Schedule No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtSchNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GridSupSch))
                        {
                            if (SW.SWGridValidate(GrdSchDt))
                            {
                                if (ChkInnerGridQty(DtData1) == false)
                                {
                                    return;
                                }
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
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

        private void TxtSSchNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RnDSupSch");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSchNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RnDSupSch");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void TxtSSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RnDSupSch");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void TxtSSchNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSchNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSchNo.Text != "")
                {
                    GrdSSuppSch.Rows.Clear();
                    DataTable DT = BL.SupSchselect("SelectHd", TxtSSchNo.Text,"","","","","",MdlAuto.StrUserName,"","");
                    if (DT.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            GrdSSuppSch.Rows[i].Cells[0].Value = DT.Rows[i]["ScheduleNo"].ToString();
                            GrdSSuppSch.Rows[i].Cells[1].Value = DT.Rows[i]["SupplierCode"].ToString();
                            GrdSSuppSch.Rows[i].Cells[2].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[i]["SupplierCode"].ToString());
                            GrdSSuppSch.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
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

        private void GrdSSuppSch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSSuppSch.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdSSuppSch.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdSSuppSch.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                        //FrmRnDSupSch_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdSSuppSch.CurrentRow.Cells[5].Value);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdSSuppSch.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSchNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtSchAcc.Text = sps[1];
                        DisplayHeaderTable(sp);
                        DisplayDtTable(sp);
                        DisplayInner("SelectInner",sp);
                        TbCtrlSupplierSchedule.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbCtrlSupplierSchedule.Focus();
                    }
                    else if (GrdSSuppSch.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                        StrAction = "Delete";
                       // FrmRnDSupSch_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This Schedule No", "Tbl_SupGrnHd", "ScheduleNo", Convert.ToString(GrdSSuppSch.CurrentRow.Cells[0].Value), "", "", "Supplier GRN"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.RnDSupSchselect("Delete", Convert.ToString(GrdSSuppSch.CurrentRow.Cells[0].Value));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSchNo.Clear();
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSuppSch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSuppSch);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSuppSch_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSuppSch);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDSupSch_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "0";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    GrdSchDt.Rows.Clear();  
                    GridSupSch.Rows.Clear();                   
                    SW.SWCntrlsClear(this);                                      
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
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

        private void TbCtrlSupplierSchedule_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSupplierSchedule.SelectedTab.Text == "Edit")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    GrdSchDt.Rows.Clear();
                    GridSupSch.Rows.Clear();
                    SW.SWCntrlsClear(this);      
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("R & D", "Purchase Order Schedule");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData.Rows.Clear();
                        DtData1.Rows.Clear();
                        GrdSchDt.Rows.Clear();
                        GridSupSch.Rows.Clear();
                        SW.SWCntrlsClear(this);      
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSSchNo.Clear();
                FillGrid();
                TxtSSchNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GridSupSch_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupSch);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSchDt);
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
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDSupSch");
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
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLoc, LblHelp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = false;
                CodeGen();
            }
        }      
    }
}
