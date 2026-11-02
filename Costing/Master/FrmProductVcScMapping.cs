using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmProductVcScMapping : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        int _intIncNo;
        string StrAction, ErrorResult;

        public FrmProductVcScMapping()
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

        private void RevisionNo()
        {
            DataTable Dtbank = new DataTable();
            DataTable Dt = new DataTable();
            Dtbank = BL.ProductwiseSubconExternalHt("SC1", txtProductCode.Text, TxtProductName.Text, txtRevisionNo.Text, txtRevisionDate.Text,"", Dt, "", 1, 100);

            if (Dtbank.Rows.Count > 0)
            {
                if (Dtbank.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                    txtRevisionNo.Text = RevNo.ToString();
                }
                else
                {
                    txtRevisionNo.Text = "1";
                }
            }
            else
            {
                txtRevisionNo.Text = "1";
            }
            txtRevisionDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SProductCode":
                        SW.SWComSearch("select distinct a.ProductNo,b.ProductName,a.RevNo,a.RevDate  from Tbl_ProductwiseExternalHd a,Tbl_Productdetailshd b where a.ProductNo=b.ProductNo", "SProductCode", "a.ProductNo", "b.ProductName", this, "where", "Product No", "Product Name", "Desc", "a.RevNo", "Revision No", "a.RevDate", "Rev Date", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        string sql = "select MaterialCode,MaterialName from Tbl_BOMNewDt where CategoryCode='RM' and PartCode='" + txtProductCode.Text + "'   and  BOMNo in (select MAX(bomNo) from Tbl_BOMNewDt where PartCode='" + txtProductCode.Text + "')  ";
                        SW.SWComSearch(sql, "Item", "MaterialCode", "MaterialName", this, "where", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                        SW.SWComSearch("select distinct OperationCode,OperationName from Tbl_Operation", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProductCode":
                        SW.SWComSearch("select distinct ProductNo ,ProductName from Tbl_ProductDetailsHd", "ProductCode", "ProductNo", "ProductName", this, "", "Product No", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "ProductCode":
                    //    SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd", "ProductCode", "ItemCode", "ItemName", this, "", "Product No", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "SProductProcess":
                        SW.SWComSearch("select distinct a.ProductNo,b.ProductName,a.RevNo,a.RevDate  from Tbl_ProductwiseExternalHd a,Tbl_Productdetailshd b where a.ProductNo=b.ProductNo", "SProductProcess", "a.ProductNo", "b.ProductName", this, "where", "Product No", "Product Name", "Desc", "a.RevNo", "Revision No", "a.RevDate", "Rev Date", "", "", "", "", "", "", "", 0, "");
                        break;

                     case "Subcontractor":
                        SW.SWComSearch("select distinct PartyCode,PartyName  from Tbl_VendorHd ", "Subcontractor", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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


                    case "ProductCode":
                        txtProductCode.Text = FrmView.listvar;
                        TxtProductName.Text = FrmView.ListSubVar;
                        break;
                    case "SProductCode":
                        txtSProductNo.Text = FrmView.listvar;
                        break;
                    case "SProductProcess":
                        txtProductNo.Text = FrmView.listvar;
                        break;

                    case "Item":
                        int RowCount = GridSCProcess.RowCount;
                        if ((GridSCProcess.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (SW.SWGridCheckReapted(GridSCProcess, FrmView.listvar, 0))
                            //{
                            RowCount = GridSCProcess.RowCount;
                            GridSCProcess.Rows.Add();
                            GridSCProcess.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GridSCProcess.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GridSCProcess.Rows[RowCount - 1].Cells[2].Selected = true;
                            GridSCProcess.CurrentCell = GridSCProcess.Rows[RowCount - 1].Cells[2];
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This Part Already Exist");
                            //}


                        }
                        else
                        {

                            //if (SW.SWGridCheckReapted(GridSCProcess, FrmView.listvar, 0))
                            //{
                            //    RowCount = GridSCProcess.RowCount;
                            GridSCProcess.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GridSCProcess.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GridSCProcess.CurrentRow.Cells[2].Selected = true;
                            GridSCProcess.CurrentCell = GridSCProcess.CurrentRow.Cells[2];
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This Part Already Exist");
                            //}

                        }
                        break;

                    case "Operation":

                        int RowCount1 = GridSCProcess.RowCount;
                        if ((GridSCProcess.CurrentCell.RowIndex + 1) == RowCount1)
                        {

                            if (SW.SWGridCheckReaptedTwo(GridSCProcess, Convert.ToString(GridSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[0].Value), FrmView.listvar, 0, 3))
                            {
                                RowCount1 = GridSCProcess.RowCount;
                                GridSCProcess.Rows.Add();
                                GridSCProcess.Rows[RowCount1 - 1].Cells[3].Value = FrmView.listvar;
                                GridSCProcess.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar;
                                GridSCProcess.Rows[RowCount1 - 1].Cells[5].Selected = true;
                                GridSCProcess.CurrentCell = GridSCProcess.Rows[RowCount1 - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist");
                            }


                        }
                        else
                        {

                            if (SW.SWGridCheckReaptedTwo(GridSCProcess, Convert.ToString(GridSCProcess.Rows[GridSCProcess.CurrentRow.Index].Cells[0].Value), FrmView.listvar, 0, 3))
                            {
                                RowCount1 = GridSCProcess.RowCount;
                                GridSCProcess.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GridSCProcess.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                                GridSCProcess.CurrentRow.Cells[5].Selected = true;
                                GridSCProcess.CurrentCell = GridSCProcess.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist");
                            }


                        }
                        break;
                    case "Subcontractor":

                        int RowCount2 = GridSCProcess.RowCount;
                        if ((GridSCProcess.CurrentCell.RowIndex + 1) == RowCount2)
                        {

                                RowCount1 = GridSCProcess.RowCount;
                                GridSCProcess.Rows.Add();
                                GridSCProcess.Rows[RowCount1 - 1].Cells[9].Value = FrmView.listvar;
                                GridSCProcess.Rows[RowCount1 - 1].Cells[2].Value = FrmView.ListSubVar;
                                GridSCProcess.Rows[RowCount1 - 1].Cells[3].Selected = true;
                                GridSCProcess.CurrentCell = GridSCProcess.Rows[RowCount1 - 1].Cells[3];
                       }
                        else
                        {
                                 RowCount1 = GridSCProcess.RowCount;
                                GridSCProcess.CurrentRow.Cells[9].Value = FrmView.listvar;
                                GridSCProcess.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GridSCProcess.CurrentRow.Cells[3].Selected = true;
                                GridSCProcess.CurrentCell = GridSCProcess.CurrentRow.Cells[3];
                            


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
                    Type = "I";
                    RevisionNo();
                    InsertHeader(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "U";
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

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("OscNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Sno", typeof(double)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubContractor", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpName", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProcessCostQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("UnitRate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProcessCost", typeof(String)));


            for (int i = 0; i < GridSCProcess.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["OscNo"] = i + 1;
                //DRow["OscNo"] = txtRevisionNo.Text;
                DRow["Sno"] = i + 1;
                DRow["ItemCode"] = Convert.ToString(GridSCProcess.Rows[i].Cells[0].Value);
                DRow["ItemName"] = Convert.ToString(GridSCProcess.Rows[i].Cells[1].Value);
                DRow["SubContractor"] = Convert.ToString(GridSCProcess.Rows[i].Cells[9].Value);
                DRow["OpCode"] = Convert.ToString(GridSCProcess.Rows[i].Cells[3].Value);
                DRow["OpName"] = Convert.ToString(GridSCProcess.Rows[i].Cells[4].Value);
                DRow["ProcessCostQty"] = Convert.ToString(GridSCProcess.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GridSCProcess.Rows[i].Cells[6].Value);
                DRow["UnitRate"] = Convert.ToString(GridSCProcess.Rows[i].Cells[7].Value);
                DRow["ProcessCost"] = Convert.ToString(GridSCProcess.Rows[i].Cells[8].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.ProductwiseSubconExternalHt(FlagType, txtProductCode.Text, TxtProductName.Text, txtRevisionNo.Text, txtRevisionDate.Text,txtRevisionNo.Text, DtData, "", 1, 1);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridSCProcess.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Process wise Subcontract process Cost-External");
                StrAction = "Save";
                // SW.SWFormButtonStatus(this, "Save");
                txtProductCode.Focus();
                RevisionNo();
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
                    if (SW.SWGridValidate(GridSCProcess))
                    {

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord();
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
                    // SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GridSCProcess.Rows.Clear();
                    SW.SetFunctionalrights("Costing", "Process wise Subcontract process Cost-External");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";

                    // FillGrid();
                    GridSCProcess.Focus();
                    BtnSubmit.Enabled = true;
                    RevisionNo();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSProductNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SProductCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSProductNo_Enter(object sender, EventArgs e)
        {

        }

        private void txtSProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

        private void txtSProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SProductCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

        private void txtSProductNo_Leave(object sender, EventArgs e)
        {

        }

        private void txtSProductNo_TextChanged(object sender, EventArgs e)
        {
            try
            {

                if (txtSProductNo.Text != "")
                {
                    GrdSSCProcess.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.ProductwiseSubconExternalHt("TextChange", txtSProductNo.Text, "", "", "","", Dt, "", 1, 1);
                    int row = Dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSSCProcess.Rows.Add();
                            GrdSSCProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ProductNo"].ToString();
                            GrdSSCProcess.Rows[i].Cells[1].Value = Dt.Rows[i]["ProductName"].ToString();
                            GrdSSCProcess.Rows[i].Cells[2].Value = Dt.Rows[i]["RevNo"].ToString();
                            GrdSSCProcess.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");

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

        private void FillGrid()
        {
            GrdSSCProcess.Rows.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.ProductwiseSubconExternalHt("S", "", "", txtRevisionNo.Text, txtRevisionDate.Text,"", Dt, "", 1, 1);
            int row = Dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSSCProcess.Rows.Add();
                    GrdSSCProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ProductNo"].ToString();
                    GrdSSCProcess.Rows[i].Cells[1].Value = Dt.Rows[i]["ProductName"].ToString();
                    GrdSSCProcess.Rows[i].Cells[2].Value = Dt.Rows[i]["RevNo"].ToString();
                    GrdSSCProcess.Rows[i].Cells[3].Value = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");

                }
            }
        }




        public void DisplayDtTable(String ProductCode, string Revno)
        {
            try
            {
                GridSCProcess.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.ProductwiseSubconExternalHt("S1", ProductCode, "", Revno, txtRevisionDate.Text,"", Dt, "", 1, 1);
                int row = Dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GridSCProcess.Rows.Add();
                        GridSCProcess.Rows[i].Cells[0].Value = Dt.Rows[i]["ItemCode"].ToString();
                        GridSCProcess.Rows[i].Cells[1].Value = Dt.Rows[i]["ItemName"].ToString();
                        GridSCProcess.Rows[i].Cells[9].Value = Dt.Rows[i]["Subcontractor"].ToString();
                        GridSCProcess.Rows[i].Cells[2].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", Dt.Rows[i]["Subcontractor"].ToString());
                        GridSCProcess.Rows[i].Cells[3].Value = Dt.Rows[i]["Opcode"].ToString();
                        GridSCProcess.Rows[i].Cells[4].Value = Dt.Rows[i]["OpName"].ToString();
                        GridSCProcess.Rows[i].Cells[5].Value = Dt.Rows[i]["ProcessCostQty"].ToString();
                        GridSCProcess.Rows[i].Cells[6].Value = Dt.Rows[i]["Uom"].ToString();
                        GridSCProcess.Rows[i].Cells[7].Value = Dt.Rows[i]["UnitRate"].ToString();
                        GridSCProcess.Rows[i].Cells[8].Value = Dt.Rows[i]["ProcessCost"].ToString();
                    }
                }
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
                txtSProductNo.Clear();
                FillGrid();
                txtSProductNo.Focus();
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
                SW.SWGridColor(GridSCProcess);
                SW.SWRowHeaderNo(GridSCProcess);
                SW.SWGridColor(GrdSSCProcess);
                SW.SWRowHeaderNo(GrdSSCProcess);
                SW.SetFunctionalrights("Costing", "Process wise Subcontract process Cost-External");
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                txtProductCode.Focus();
                RevisionNo();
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
                // SW.SetFunctionalrights("Stores", "Stock Journal");
                SW.SWCallSave(this, "EXIT");
                //SW.SWFormButtonStatus(this, "Exit");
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
                if (tbCalib.SelectedTab.Text == "Edit")
                {
                    GridSCProcess.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridSCProcess.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        BtnSubmit.Enabled = true;
                        RevisionNo();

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

        private void GrdSSCProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdSSCProcess.CurrentCell.ColumnIndex == 4)
                {
                    SW.SetFunctionalrights("Costing", "Process wise Subcontract process Cost-External");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    txtProductCode.Text = Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[0].Value);
                    TxtProductName.Text = Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[1].Value);
                    txtRevisionNo.Text = Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[2].Value);
                    txtRevisionDate.Text = Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[3].Value);
                    DisplayDtTable(Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[0].Value), Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[2].Value));
                    tbCalib.SelectedTab = Add;
                    txtProductCode.Focus();
                    //SW.SWFormButtonStatus(this, "Update");
                    //BtnSubmit.Text = "&View";

                }

                if (GrdSSCProcess.CurrentCell.ColumnIndex == 5)
                {
                    SW.SetFunctionalrights("Costing", "Process wise Subcontract process Cost-External");
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.ProductwiseSubconExternalHt("D", Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[0].Value), "", Convert.ToString(GrdSSCProcess.Rows[GrdSSCProcess.CurrentRow.Index].Cells[2].Value), "","", DeleteDtData, "", 1, 1);
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            txtSProductNo.Clear();
                            FillGrid();
                            RevisionNo();
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

        private void GrdSSCProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSCProcess);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSCProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSCProcess);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {


                if (GridSCProcess.CurrentCell.ColumnIndex >= 5 && GridSCProcess.CurrentCell.ColumnIndex <= 8)
                {
                    Calcalate();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GridSCProcess.CurrentCell.ColumnIndex >= 5 && GridSCProcess.CurrentCell.ColumnIndex <= 8)
                {
                    Calcalate();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridSCProcess.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                    FrmV.Show(this);
                }
                if (GridSCProcess.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                    FrmV.Show(this);
                }
                if (GridSCProcess.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Subcontractor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    //   SW.SWGridLastColRowGen(GridSCProcess, 1, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridSCProcess.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }

                    if (GridSCProcess.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }
                    if (GridSCProcess.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Subcontractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridSCProcess);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridSCProcess.Rows.Insert(GridSCProcess.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridSCProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GridSCProcess.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }
                    if (GridSCProcess.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("ConvItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }
                    if (GridSCProcess.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Subcontractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSCProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSCProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSCProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {

        }

        /*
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
                               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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
                               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

                */

        private void txtProductCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProductCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

        private void txtProductCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ProductCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        protected void Calcalate()
        {
            double Qty = 0, UnitRate = 0, ProcessCost = 0, Total = 0;
            for (int i = 0; i < GridSCProcess.Rows.Count; i++)
            {
                Qty = Convert.ToDouble(GridSCProcess.Rows[i].Cells[5].Value);
                UnitRate = Convert.ToDouble(GridSCProcess.Rows[i].Cells[7].Value);
                Total = Qty * UnitRate;
                GridSCProcess.Rows[i].Cells[8].Value = Total.ToString();
            }
        }

        private void txtProductCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

        private void txtSProductNo_VisibleChanged(object sender, EventArgs e)
        {

        }

        private void txtProductCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    string[] Productcode = txtProductCode.Text.Split('-');
            //    txtProductCode.Text = Productcode[0].Trim();
            //    DataSet Ds = new DataSet();
            //    Ds = BL.SelectSearch("", "PRODUCTBOMCHANGE", txtProductCode.Text);
            //    string ErrorResult = objBusinessLayer.checkErrorinDatatable(Ds.Tables[0]);
            //    if (ErrorResult == "No Error")
            //    {
            //        TxtProductName.Text = Ds.Tables[0].Rows[0]["Product Name"].ToString();
            //    }
            //    else if (ErrorResult == "No Records")
            //    {

            //    }
            //    RevisionNo();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtProductNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SProductProcess");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
            FrmV.Show(this);
        }

        private void txtProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SProductProcess");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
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

        private void txtProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SProductProcess");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductVsSCProcess");
                FrmV.Show(this);
            }
            e.Handled = true;
        }

        private void txtProductNo_Leave(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void txtProductNo_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRPVcScM.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.ProductwiseSubconExternalHt("ProductProcess", txtProductNo.Text, "", "", "","", dt, "", 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRPVcScM.Rows.Add();
                    GrdRPVcScM[i, 1] = dt.Rows[i - 1]["RevNo"].ToString();
                    GrdRPVcScM[i, 2] = dt.Rows[i - 1]["RevDate"].ToString();
                    GrdRPVcScM[i, 3] = dt.Rows[i - 1]["ProductNo"].ToString();
                    GrdRPVcScM[i, 4] = dt.Rows[i - 1]["ProductName"].ToString();
                    GrdRPVcScM[i, 5] = dt.Rows[i - 1]["ItemCode"].ToString();
                    GrdRPVcScM[i, 6] = dt.Rows[i - 1]["ItemName"].ToString();
                    GrdRPVcScM[i, 7] = dt.Rows[i - 1]["SubContractor"].ToString();
                    GrdRPVcScM[i, 8] = dt.Rows[i - 1]["OpCode"].ToString();
                    GrdRPVcScM[i, 9] = dt.Rows[i - 1]["OpName"].ToString();
                    GrdRPVcScM[i, 10] = dt.Rows[i - 1]["ProcessCostQty"].ToString();
                    GrdRPVcScM[i, 11] = dt.Rows[i - 1]["UOM"].ToString();
                    GrdRPVcScM[i, 12] = dt.Rows[i - 1]["UnitRate"].ToString();
                    GrdRPVcScM[i, 13] = dt.Rows[i - 1]["ProcessCost"].ToString();
                   
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRPVcScM);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRPVcScM.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtProductNo.Clear();
            GrdRPVcScM.Rows.Count = 1;
        }




    }
}


