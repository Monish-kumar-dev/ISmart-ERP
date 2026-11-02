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
    public partial class FrmProductionGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;

        public FrmProductionGrn()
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
                SW.SWLabelColor(this);
                SW.SWGridColor(GridIssueItem);
                SW.SWGridColor(GridReturnItem);
                SW.SetFunctionalrights("Stores", "Production GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ProductionGrnHd", "IncNo", "LocationCode", "AccYear", txtAccYear.Text, TxtLocationCode.Text);
                Txtinc.Text = _intIncNo.ToString();
                txtPrdGrnNo.Text = "PRG" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtPrdGrnDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                    SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ProductionReq":
                    //SW.SWComSearch("select ProdRequestNo,ProdRequestDate,SubContCode,PartyName from Tbl_productionReqHd a,Tbl_VendorHd c where a.SubContCode=c.partycode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtLocationCode.Text + "' and SubContCode='" + txtSCCode.Text + "' and not exists (select * from Tbl_ProductionGrnHd b where a.ProdRequestNo=b.ProductionRequestNo and AccYear='" + MdlAuto.StrAccYear + "')", "ProductionReq", "A.ProdRequestNo", "a.ProdRequestDate", this, "where", "Req No", "Req Date", "ASC", "SubContCode", "SubCon Code", "PartyName", "SubCon Name", "", "", "", "", "", "", "", 0, "");
                    // SW.SWComSearch("select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,c.PartyName from Tbl_productionReqHd a,ViwPrdReqGrnPnd b,Tbl_VendorHd c,ViwProdGateinward d where a.ProdRequestNo=b.ProdRequestNo and a.SubContCode=c.partycode and a.ItemCode=d.itemcode and a.SubContCode=d.VendorCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtLocationCode.Text + "' and  d.InwardNo='" + TxtInwardNo.Text + "' and a.SubContCode='" + txtSCCode.Text + "'", "ProductionReq", "a.ProdRequestNo", "a.ProdRequestDate", this, "where", "Req No", "Req Date", "desc", "a.SubContCode", "SubCon Code", "c.PartyName", "SubCon Name", "", "", "", "", "", "", "", 0, "");
                     SW.SWComSearch("select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,c.PartyName from Tbl_productionReqHd a,ViwPrdReqGrnPnd b,Tbl_VendorHd c,ViwProdGateinward d where a.ProdRequestNo=b.ProdRequestNo and a.SubContCode=c.partycode  and a.SubContCode=d.VendorCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtLocationCode.Text + "' and  d.InwardNo='" + TxtInwardNo.Text + "' and a.SubContCode='" + txtSCCode.Text + "'", "ProductionReq", "a.ProdRequestNo", "a.ProdRequestDate", this, "where", "Req No", "Req Date", "desc", "a.SubContCode", "SubCon Code", "c.PartyName", "SubCon Name", "", "", "", "", "", "", "", 0, "");
                     //SW.SWComSearch("select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,c.PartyName from Tbl_productionReqHd a,ViwPrdReqGrnPnd b,Tbl_VendorHd c where a.ProdRequestNo=b.ProdRequestNo and a.SubContCode=c.partycode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + TxtLocationCode.Text + "' and  d.InwardNo='" + TxtInwardNo.Text + "' and a.SubContCode='" + txtSCCode.Text + "'", "ProductionReq", "a.ProdRequestNo", "a.ProdRequestDate", this, "where", "Req No", "Req Date", "desc", "a.SubContCode", "SubCon Code", "c.PartyName", "SubCon Name", "", "", "", "", "", "", "", 0, "");
                
                    break;
                case "ProductionGrn":
                    string str1 = "select distinct ProductionGrnNo,ProductionGrnDate from Tbl_ProductionGrnHd  where AccYear='" + MdlAuto.StrAccYear + "' ";
                          if (TxtSItemCode.Text != "")
                        {
                            str1 = str1 + " and" + " " + "ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        if (TxtSSubCode.Text != "")
                        {
                            str1 = str1 + " and" + " " + "VendorCode=" + "'" + TxtSSubCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "ProductionGrn", "ProductionGrnNo", "ProductionGrnDate", this, "where", "Production GrnNo", "Production GRN Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ProdGrnItemEdit":
                    string str2 = "select a.ItemCode,b.ItemName from Tbl_ProductionGrnHd a,ViwItemAllDetails b where a.ItemCode=b.itemcode";

                    if (TxtSDesMemoNo.Text != "")
                    {
                        str2 = str2 + " and" + " " + "a.ProductionGrnNo=" + "'" + TxtSDesMemoNo.Text + "'";
                    }
                    if (TxtSSubCode.Text != "")
                    {
                        str2 = str2 + " and" + " " + "a.VendorCode=" + "'" + TxtSSubCode.Text + "'";
                    }

                    SW.SWComSearch(str2, "ProdGrnItemEdit", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ProdGrnSCEdit":
                    string str3 = "select a.VendorCode,b.PartyName from Tbl_ProductionGrnHd a,Tbl_VendorHd b where a.VendorCode=b.PartyCode";

                    if (TxtSDesMemoNo.Text != "")
                    {
                        str3 = str3 + " and" + " " + "a.ProductionGrnNo=" + "'" + TxtSDesMemoNo.Text + "'";
                    }
                    if (TxtSItemCode.Text != "")
                    {
                        str3 = str3 + " and" + " " + "a.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                    }

                    SW.SWComSearch(str3, "ProdGrnSCEdit", "a.VendorCode", "b.PartyName", this, "where", "SubContCode", "SubContName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "GateInward":
                    SW.SWComSearch("select  a.InwardNo,a.InwardDate,a.VendorCode,a.VendorName,a.DCNo,a.DCDate  from viwpndgateinwardprodgrn a where a.VendorType in('SubContractor','Both') and a.LocationCode='" + TxtLocationCode.Text + "' and  a.AccYear='" + MdlAuto.StrAccYearNew + "'", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorCode", "Vendor Code", "a.VendorName", "Vendor Name", "a.DcNo", "DC No", "a.DcDate", "DC Date", "", "", "", 0, "");
                    break;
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
                        CodeGen();
                        break;
                    case "ProductionGrn":
                        TxtSDesMemoNo.Text = FrmView.listvar;
                        break;
                    case "ProdGrnItemEdit":
                        TxtSItemCode.Text = FrmView.listvar;
                        break;
                    case "ProdGrnSCEdit":
                        TxtSSubCode.Text = FrmView.listvar;
                        break;
                    case "ProductionReq":
                        txtPrdReqNo.Text = FrmView.listvar;
                        txtPrdReqDate.Text =Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        txtSCCode.Text = FrmView.ListSubVar1;
                        txtScName.Text = FrmView.ListSubVar2;
                        FillDetails();
                        break;
                    case "GateInward":
                        TxtInwardNo.Text = FrmView.listvar;
                        TxtinwardDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        txtSCCode.Text = FrmView.ListSubVar1;
                        txtScName.Text = FrmView.ListSubVar2;
                        TxtScDCNo.Text = FrmView.ListSubVar3;
                        TxtScDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar4).ToString("dd/MM/yyyy");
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

        private void FillDetails()
        {
            DataTable Dt = new DataTable();
            Dt = BL.ProductionGrnselect("Process", txtPrdReqNo.Text, "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                TxtItemCode.Text = Convert.ToString(Dt.Rows[0]["ItemCode"]);
                TxtItemName.Text = Convert.ToString(Dt.Rows[0]["ItemName"]);
                TxtJobcardNo.Text = Convert.ToString(Dt.Rows[0]["JobCardNo"]);
            }
           
            Dt = BL.ProductionGrnselect("Process1", txtPrdReqNo.Text, "", "", "", "", "");
            GridReturnItem.Rows.Clear();
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GridReturnItem.Rows.Add();
                    GridReturnItem.Rows[i].Cells[0].Value = Dt.Rows[i]["Type"].ToString();
                    GridReturnItem.Rows[i].Cells[1].Value = Dt.Rows[i]["RetItemCode"].ToString();
                    GridReturnItem.Rows[i].Cells[2].Value = Dt.Rows[i]["ItemName"].ToString();
                    GridReturnItem.Rows[i].Cells[3].Value = Dt.Rows[i]["RetItemQuatity"].ToString();
                }
            }
            Dt = BL.ProductionGrnselect("Process2", txtPrdReqNo.Text, "", "", "", "", "");
            GridIssueItem.Rows.Clear();
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GridIssueItem.Rows.Add();
                    GridIssueItem.Rows[i].Cells[0].Value = "Component";
                    GridIssueItem.Rows[i].Cells[1].Value = Dt.Rows[i]["ItemCode"].ToString();
                    GridIssueItem.Rows[i].Cells[2].Value = Dt.Rows[i]["ItemName"].ToString();
                    GridIssueItem.Rows[i].Cells[3].Value = Dt.Rows[i]["Quatity"].ToString();
                    GridIssueItem.Rows[i].Cells[7].Value = Dt.Rows[i]["Type"].ToString();
                    GridIssueItem.Rows[i].Cells[8].Value = Dt.Rows[i]["FromStock"].ToString();
                    DataTable Dt1 = new DataTable();
                    if (Convert.ToString(SW.SWGet_Name("Chkassembly", "Tbl_productionReqHd", "ProdRequestNo", txtPrdReqNo.Text))== "Bom Assembly")
                    {
                        Dt1 = BL.ProductionGrnselect("WarehouseStockAssembl", "", TxtLocationCode.Text, txtSCCode.Text, Dt.Rows[i]["ItemCode"].ToString(), TxtJobcardNo.Text, "");
                    }
                    else if (Convert.ToString(SW.SWGet_Name("Chkassembly", "Tbl_productionReqHd", "ProdRequestNo", txtPrdReqNo.Text))=="SemiFinished Assembly")
                    {
                        Dt1 = BL.ProductionGrnselect("WarehouseStockSemi", "", TxtLocationCode.Text, txtSCCode.Text, Dt.Rows[i]["ItemCode"].ToString(), TxtJobcardNo.Text, "");
                    }
                    else
                    {
                        Dt1 = BL.ProductionGrnselect("WarehouseStock", "", TxtLocationCode.Text, txtSCCode.Text, Dt.Rows[i]["ItemCode"].ToString(), "", "");
                    }
                    if (Dt1.Rows.Count > 0)
                    {
                        GridIssueItem.Rows[i].Cells[4].Value = Dt1.Rows[0]["Qty"].ToString();
                    }

                }
            }
        }

        private void GridSheet_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {

        }

        private void BtnCutOk_Click(object sender, EventArgs e)
        {
            GrpMain.Visible = true;
            GrbShearing.Visible = false;
            TabcuttingPlan.Visible = true;

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtPrdSchNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductionReq");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.ShowDialog(this);
        }

        private void txtPrdSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProductionReq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void txtPrdSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductionReq");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Production GRN");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                GridReturnItem.Rows.Clear();
                GridIssueItem.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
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
                    if (SW.ChkReverseData("GRN No", "Tbl_SCInspHD", "GRNNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "", "", "Receiving Inspection (SubContractor)")==false)
                    {
                        return;
                    }
                }

                if (GridValidate() == false)
                {
                    TabcuttingPlan.SelectedTab =IssueItem;
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GridReturnItem))
                    {
                        if (SW.SWGridValidate(GridIssueItem))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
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
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtLocationCode.Text + txtPrdGrnNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DtData.Columns.Add(new DataColumn("PType", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReturnItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReturnQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            DtData1.Columns.Add(new DataColumn("PType", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("IssueQty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("NeedQty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ExcessQty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GridReturnItem.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PType"] = Convert.ToString(GridReturnItem.Rows[i].Cells[0].Value);
                DRow["ReturnItemCode"] = Convert.ToString(GridReturnItem.Rows[i].Cells[1].Value);
                DRow["ReturnQty"] = Convert.ToString(GridReturnItem.Rows[i].Cells[3].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            for (int i = 0; i < GridIssueItem.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PType"] = Convert.ToString(GridIssueItem.Rows[i].Cells[0].Value);
                DRow1["ItemCode"] = Convert.ToString(GridIssueItem.Rows[i].Cells[1].Value);
                DRow1["IssueQty"] = Convert.ToString(GridIssueItem.Rows[i].Cells[3].Value);
                DRow1["StockQty"] = Convert.ToString(GridIssueItem.Rows[i].Cells[4].Value);
                DRow1["NeedQty"] = Convert.ToString(GridIssueItem.Rows[i].Cells[5].Value);
                DRow1["ExcessQty"] = Convert.ToString(GridIssueItem.Rows[i].Cells[6].Value);
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }


            DtInsert = BL.InsertProductionGrn(com.ToString(), Txtinc.Text, txtAccYear.Text, txtPrdGrnDate.Text,
                txtPrdReqNo.Text, TxtLocationCode.Text, txtSCCode.Text, "",
            TxtItemCode.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, DtAllocate1, TxtInwardNo.Text, TxtJobcardNo.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridReturnItem.Rows.Clear();
                GridIssueItem.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Production GRN");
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

        private void FillGrid()
        {
            DataTable Dt = new DataTable();
            Dt = BL.ProductionGrnselect("FillGrid", txtPrdReqNo.Text, "", "", "", "", "");

            int row = Dt.Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = Dt;
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = Dt;
                GrdFillGrid.Refresh();
            }
           

        }

        private void FillGrid1()
        {
            DataTable Dt = new DataTable();
            Dt = BL.ProductionGrnselect("FillGrid1", txtPrdReqNo.Text, "", "", "", "", "");

            int row = Dt.Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = Dt;
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            else
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = Dt;
                GrdFillGrid.Refresh();
            }

        }

        private void TbSubDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbSubDc.SelectedTab.Text == "Edit")
            {
                FillGrid();
                
            }
        }

        private void GrdFillGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFillGrid.CurrentCell.ColumnIndex == 4)
            {
                SW.SetFunctionalrights("Stores", "Production GRN");
                StrAction = "Update";
                BtnSubmit.Text = "&Update";
                string sp = (Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                string[] sps;

                sps = sp.Split("/".ToCharArray());
              //  txtPrdGrnNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                txtPrdGrnDate.Text = GrdFillGrid.CurrentRow.Cells["GrnDt"].Value.ToString();
                txtSCCode.Text = GrdFillGrid.CurrentRow.Cells["SubContCode"].Value.ToString();
                txtScName.Text = GrdFillGrid.CurrentRow.Cells["SubContName"].Value.ToString();
                txtAccYear.Text = sps[1];
                DisplayHeaderTable("SelectHD", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                DisplayIssueTable("SelectIssueItem", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                DisplayRetitemTable("SelectRetItem", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                TbSubDc.SelectedTab = Add;
                SW.SWFormButtonStatus(this, "Update");
            }
            else if (GrdFillGrid.CurrentCell.ColumnIndex == 5)
            {
                SW.SetFunctionalrights("Stores", "Production GRN");
                SW.SWFormButtonStatus(this, "Delete");
                if (MdlAuto.StrDelete == "0")
                {
                    MessageBox.Show("Delete not allowed", CompanyName);
                    return;
                }

                if (SW.ChkReverseData("GRN No", "Tbl_SCInspHD", "GRNNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), "", "", "Receiving Inspection (SubContractor)"))
                {
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ProductionGrnHd", "ProductionGrnNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value));
                        DeleteDtData = BL.ProductionGrnselect("Delete", Convert.ToString(GrdFillGrid.CurrentRow.Cells["DesMemoNo"].Value), LocationCode, "", "", "", "");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtSSubCode.Clear();
                            TxtSItemCode.Clear();
                            TxtSDesMemoNo.Clear();
                            FillGrid1();
                            GridReturnItem.Rows.Clear();
                            GridIssueItem.Rows.Clear();
                            SW.SWCntrlsClear(this);
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        }
                    }
                }
            }
        }
        private void DisplayHeaderTable(string Type, string ProductionNo)
        {
            DataTable Dt = new DataTable();
            Dt = BL.ProductionGrnselect(Type, ProductionNo, "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                string sp = (Convert.ToString(Dt.Rows[0]["ProductionGrnNo"].ToString()));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                txtPrdGrnNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtPrdReqNo.Text = Dt.Rows[0]["ProductionRequestNo"].ToString();
                txtPrdReqDate.Text = Convert.ToDateTime(SW.SWGet_Name("ProdRequestDate", "Tbl_productionReqHd", "ProdRequestNo", txtPrdReqNo.Text)).ToString("dd/MM/yyyy");
                TxtItemCode.Text = Dt.Rows[0]["ItemCode"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_Itemhd", "ItemCode", TxtItemCode.Text);
                Txtinc.Text = Dt.Rows[0]["IncNo"].ToString();
                TxtInwardNo.Text = Dt.Rows[0]["GateInwardNo"].ToString();
                if (TxtInwardNo.Text != "")
                {
                    TxtinwardDt.Text = Convert.ToDateTime(SW.SWGet_Name("InwardDate", "Tbl_GateInward", "InwardNo", TxtInwardNo.Text)).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtinwardDt.Text = "";
                }
                TxtScDCNo.Text = SW.SWGet_Name("DCNo", "Tbl_GateInward", "InwardNo", TxtInwardNo.Text);
                String ScDcDate = SW.SWGet_Name("DCDate", "Tbl_GateInward", "InwardNo", TxtInwardNo.Text);
                if (ScDcDate != "")
                {
                    TxtScDcDate.Text = Convert.ToDateTime(SW.SWGet_Name("DCDate", "Tbl_GateInward", "InwardNo", TxtInwardNo.Text)).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtScDcDate.Text = "";
                }
                TxtJobcardNo.Text = Dt.Rows[0]["JobCardNo"].ToString();
            }
        }
              
        private void DisplayIssueTable(string Type, string ProductionNo)
        {
            DataTable Dt = new DataTable();
            GridIssueItem.Rows.Clear();
            Dt = BL.ProductionGrnselect(Type, ProductionNo, "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GridIssueItem.Rows.Add();
                    GridIssueItem.Rows[i].Cells[0].Value = Dt.Rows[i]["PType"].ToString();
                    GridIssueItem.Rows[i].Cells[1].Value = Dt.Rows[i]["ItemCode"].ToString();
                    GridIssueItem.Rows[i].Cells[2].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", Dt.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                    GridIssueItem.Rows[i].Cells[3].Value = Dt.Rows[i]["IssueQty"].ToString();
                    
                    DataTable Dt1 = new DataTable();
                    Dt1 = BL.ProductionGrnselect("WarehouseStockUpdate", TxtLocationCode.Text + "" + txtPrdGrnNo.Text + "/" + txtAccYear.Text, "", txtSCCode.Text, Dt.Rows[i]["ItemCode"].ToString(), "", "");
                    if (Dt1.Rows.Count > 0)
                    {
                        GridIssueItem.Rows[i].Cells[4].Value = Dt1.Rows[0]["OldQty"].ToString();
                    }
                    else
                    {
                        GridIssueItem.Rows[i].Cells[4].Value = 0.00;
                    }

                    DataTable Dt2 = new DataTable();
                    Dt2 = BL.ProductionGrnselect("BomTypeCheck", "", "", txtPrdReqNo.Text, Dt.Rows[i]["ItemCode"].ToString(), "", "");
                    if (Dt2.Rows.Count > 0)
                    {
                        GridIssueItem.Rows[i].Cells[7].Value = Dt2.Rows[0]["Type"].ToString();
                        GridIssueItem.Rows[i].Cells[8].Value = Dt2.Rows[0]["FromStock"].ToString();
                    }
                    else
                    {
                        GridIssueItem.Rows[i].Cells[7].Value = "CutBit";
                        GridIssueItem.Rows[i].Cells[8].Value = "0.00";
                    }
                    GridIssueItem.Rows[i].Cells[5].Value = Dt.Rows[i]["NeedQty"].ToString();
                    GridIssueItem.Rows[i].Cells[6].Value = Dt.Rows[i]["ExcessQty"].ToString();

                   
               
                }
                SW.SWRowHeaderNo(GridIssueItem);

            }
        }
        private void DisplayRetitemTable(string Type, string ProductionNo)
        {
            DataTable Dt = new DataTable();
            GridReturnItem.Rows.Clear();
            Dt = BL.ProductionGrnselect(Type, ProductionNo, "", "", "", "", "");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GridReturnItem.Rows.Add();
                    GridReturnItem.Rows[i].Cells[0].Value = Dt.Rows[i]["PType"].ToString();
                    GridReturnItem.Rows[i].Cells[1].Value = Dt.Rows[i]["ReturnItemCode"].ToString();
                    GridReturnItem.Rows[i].Cells[2].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", Dt.Rows[i]["ReturnItemCode"].ToString(), "", "", "", "");
                    GridReturnItem.Rows[i].Cells[3].Value = Dt.Rows[i]["ReturnQty"].ToString();
                    
                }
                SW.SWRowHeaderNo(GridReturnItem);
            }
        }

        private void GridReturnItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridReturnItem);
        }

        private void GridReturnItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridReturnItem);
        }

        private void GridIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridIssueItem);
        }

        private void GridIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridIssueItem);
        }

        private void TxtSDesMemoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductionGrn");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.ShowDialog(this);
        }

        private void TxtSDesMemoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ( e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProductionGrn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtSDesMemoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ( e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProductionGrn");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSDesMemoNo_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSDesMemoNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtSDesMemoNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtSDesMemoNo.Text != "")
            {
                DataTable Dt = new DataTable();
                Dt = BL.ProductionGrnselect("FillGrid", TxtSDesMemoNo.Text, "", "", "", "", "");
                GrdFillGrid.DataSource = Dt;
            }
        }

        private void GridIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GridIssueItem.CurrentCell.ColumnIndex == 5)
            {
                
                    Double StkQty = 0.00;
                    Double NeedQty = 0.00,Fromstock=0.00;
                    double OldQty = 0.00;
                    string Type = "", MatType = "";
                    if (GridIssueItem.CurrentRow.Cells[0].Value != null)
                    {
                        StkQty = Convert.ToDouble(GridIssueItem.CurrentRow.Cells[4].Value);
                        NeedQty = Convert.ToDouble(GridIssueItem.CurrentRow.Cells[5].Value);
                        MatType = GridIssueItem.CurrentRow.Cells[7].Value.ToString();
                        Fromstock = Convert.ToDouble(GridIssueItem.CurrentRow.Cells[8].Value);

                        //if (GridIssueItem.CurrentRow.Cells[0].Value != null)
                        //{
                            //Type = GridIssueItem.CurrentRow.Cells[0].Value.ToString();
                            //if (Type == "Component")
                            //{
                            //    if (MatType == "BOM")
                            //    {
                            //        if (Fromstock > 0)
                            //        {
                                        if (NeedQty > StkQty)
                                        {
                                            MessageBox.Show("Available Stock Qty is ::" + StkQty, SW.strCompanyName);
                                            GridIssueItem.CurrentRow.Cells[5].Value = "0.00";
                                        }
                            //        }
                            //    }
                            //}
                        //}
                    }
                  
            }
        }

        private bool GridValidate()
        {
            bool Chk;
            Chk=true;
            string Type = "";
            Double StkQty, NeedQty = 0.00;
            Double Fromstock = 0.00;
            
            double OldQty = 0.00;
            string  MatType = "";
            for (int i = 0; i < GridIssueItem.Rows.Count - 1; i++)
            {
                Type = GridIssueItem.Rows[i].Cells[0].Value.ToString();
                if (Type == "Component")
                {
                    StkQty = Convert.ToDouble(GridIssueItem.Rows[i].Cells[4].Value);
                    NeedQty = Convert.ToDouble(GridIssueItem.Rows[i].Cells[5].Value);
                    MatType = GridIssueItem.Rows[i].Cells[7].Value.ToString();
                    Fromstock = Convert.ToDouble(GridIssueItem.Rows[i].Cells[8].Value);
                    if (MatType == "BOM")
                    {
                        if (Fromstock > 0)
                        {
                            if (NeedQty == 0 || StkQty == 0)
                            {

                                MessageBox.Show("StkQty & Need Qty Should Not be empty in Row" + " " + Convert.ToInt16(i + 1), SW.strCompanyName);
                                Chk = false;
                                return Chk;
                            }
                        }
                        
                    }

                }
            }

            return Chk;

        }

        private void GridReturnItem_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void TxtInwardNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("GateInward");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.ShowDialog(this);
        }

        private void TxtInwardNo_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtInwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtInwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("GateInward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtInwardNo_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void GrdFillGrid_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdFillGrid);
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProdGrnItemEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.Show(this);
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProdGrnItemEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProdGrnItemEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSSubCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProdGrnSCEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
            FrmV.Show(this);
        }

        private void TxtSSubCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProdGrnSCEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSSubCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ProdGrnSCEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionGrn");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSSubCode.Clear();
            TxtSItemCode.Clear();
            TxtSDesMemoNo.Clear();
            FillGrid1();
        }

        private void BtnProcesss_Click(object sender, EventArgs e)
        {

            DataTable Dt = new DataTable();
            Dt = BL.ProductionGrnselect("BtnProcess", TxtSDesMemoNo.Text, "", TxtSSubCode.Text, TxtSItemCode.Text, "", MdlAuto.StrAccYear);
            GrdFillGrid.DataSource = Dt;

        }

        private void GridIssueItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
        //    for (int i = 0; i < GridIssueItem.Rows.Count - 1; i++)
        //    {
        //        if (Convert.ToDouble(GridIssueItem.Rows[i].Cells[4].Value) > Convert.ToDouble(GridIssueItem.Rows[i].Cells[5].Value))
        //        {
        //            MessageBox.Show("Need qty should not be greater than stock qty");
        //            GridIssueItem.Rows[i].Cells[5].Value = 0.00;
        //            return;

        //        }
        //    }
        }

    }
}