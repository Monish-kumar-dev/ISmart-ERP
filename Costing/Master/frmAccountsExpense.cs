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
    public partial class frmAccountsExpense : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();

        public frmAccountsExpense()
        {
            InitializeComponent();
        }

        protected void CodeGen()
        {
            DataTable Dtbank = new DataTable();
            DataTable InsertDt = new DataTable();
            Dtbank = BL.ExpenseAccount("CodeGen", InsertDt, "", "", "", "", "");
            if (Dtbank.Rows.Count > 0)
            {
                if (Dtbank.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                    TxtRevno.Text = RevNo.ToString();
                }
                else
                {
                    TxtRevno.Text = "1";
                }
            }
            else
            {
                TxtRevno.Text = "1";
            }
            TxtRevDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            DateTime dt = DateTime.Now;
            TxtYear.Text = dt.Year.ToString();
        }

        private void TblCtrlExpense_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlExpense.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        CmpMonth.Enabled = true;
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
                    if (SW.SWGridValidate(GrdWork))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            //Codegen();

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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertWorkCenter(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertWorkCenter(StrFlagtype);
            }
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                GrdWork.Rows.Clear();
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                CodeGen();
                CmpMonth.SelectedIndex = -1;
                CmpMonth.Enabled = true;
            }
        }

        private void InsertWorkCenter(String Type)
        {

            DataTable AllocateTbl = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SupplierCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Item", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description1", typeof(string)));
            DtData.Columns.Add(new DataColumn("AcceptedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UnitRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalBillAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData.Columns.Add(new DataColumn("CostHead", typeof(string)));
            for (int i = 0; i < GrdWork.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["SupplierCode"] = Convert.ToString(GrdWork.Rows[i].Cells[0].Value);
                DRow["SupplierName"] = Convert.ToString(GrdWork.Rows[i].Cells[1].Value);
                DRow["Item"] = Convert.ToString(GrdWork.Rows[i].Cells[2].Value);
                DRow["Description1"] = Convert.ToString(GrdWork.Rows[i].Cells[3].Value);
                DRow["AcceptedQty"] = Convert.ToString(GrdWork.Rows[i].Cells[4].Value);
                DRow["UnitRate"] = Convert.ToString(GrdWork.Rows[i].Cells[5].Value);
                DRow["TotalBillAmount"] = Convert.ToString(GrdWork.Rows[i].Cells[6].Value);
                DRow["Department"] = Convert.ToString(GrdWork.Rows[i].Cells[9].Value);
                DRow["CostHead"] = Convert.ToString(GrdWork.Rows[i].Cells[7].Value);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt = new DataTable();
                DtInsert = BL.ExpenseAccount("Insert", DtAllocate, "", CmpMonth.Text, TxtYear.Text, TxtRevno.Text, TxtRevDate.Text);
            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.ExpenseAccount("Update", DtAllocate, "", CmpMonth.Text, TxtYear.Text, TxtRevno.Text, TxtRevDate.Text);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                StrAction = "Save";
                // SW.SWFormButtonStatus(this, "Save");

                GrdWork.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                DtAllocate.Rows.Clear();
                FillGrid();
                CodeGen();
                BtnSubmit.Enabled = true;
                CmpMonth.Enabled = true;
                CmpMonth.SelectedIndex = -1;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            }
        }

        private void FillGrid()
        {
            try
            {
                GrdEWork.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.ExpenseAccount("FillGrid", new DataTable(), "", CmpMonth.Text, TxtYear.Text, TxtRevno.Text, TxtRevDate.Text);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEWork.Rows.Add();
                    GrdEWork.Rows[i].Cells[0].Value = dt.Rows[i]["Slno"].ToString();
                    GrdEWork.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["Sldate"]).ToString("dd/MM/yyyy");

                }
                SW.SWRowHeaderNo(GrdEWork);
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
                    case "CostHead":
                        SW.SWComSearch("Select Subgroup_code ,Subgroup_name  from  Tbl_SubGroupCosting where 1=1 ", "CostHead", "Subgroup_code", "Subgroup_name", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Department":
                        SW.SWComSearch("Select DepartmentCode ,DepartmentName from  Tbl_DepartmentMaster  where 1=1 ", "Department", "DepartmentCode", "DepartmentName", this, "where", "Department Code", "Department Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":
                        SW.SWComSearch("Select Distinct CustomerCode,CustomerName  from viwallvendors where 1=1 ", "Supplier", "CustomerCode", "CustomerName", this, "where", "Party Code", "Party Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Slno":
                        SW.SWComSearch("select Distinct Slno,Sldate from Tbl_PartyExpenceHT where Flag='E' ", "Slno", "Slno", "Sldate", this, "where", "Sl No", "Sl Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        SW.SWComSearch("select  ItemCode ,ItemName  from Tbl_itemhd where 1 =1 ", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;
                    case "RevNoRpt":
                        SW.SWComSearch("select Distinct Slno,Sldate from Tbl_PartyExpenceHT where Flag='E' ", "RevNoRpt", "Slno", "Sldate", this, "where", "Sl No", "Sl Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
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

                    case "CostHead":
                        int RowCount = GrdWork.RowCount;
                        
                            if ((GrdWork.CurrentCell.RowIndex + 1) == RowCount)
                            {
                               
                                    RowCount = GrdWork.RowCount;
                                    GrdWork.Rows.Add();
                                    GrdWork.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;
                                    GrdWork.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;
                             
                               
                            }
                            else
                            {
                                GrdWork.CurrentRow.Cells[7].Value = FrmView.listvar;
                                GrdWork.CurrentRow.Cells[8].Value = FrmView.ListSubVar;
                                GrdWork.CurrentCell = GrdWork.CurrentRow.Cells[10];

                            }
                        
                        break;
                    case "Department":
                        int RowCount1 = GrdWork.RowCount;
                        if ((GrdWork.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            RowCount1 = GrdWork.RowCount;
                            GrdWork.Rows.Add();
                            GrdWork.Rows[RowCount1 - 1].Cells[9].Value = FrmView.listvar;
                            GrdWork.Rows[RowCount1 - 1].Cells[10].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            GrdWork.CurrentRow.Cells[9].Value = FrmView.listvar;
                            GrdWork.CurrentRow.Cells[10].Value = FrmView.ListSubVar;
                            // GrdWorkHead.CurrentCell = GrdWorkHead.Rows.Cells[13];
                        }
                        break;
                    case "Item":
                        int RowCount12 = GrdWork.RowCount;
                        if ((GrdWork.CurrentCell.RowIndex + 1) == RowCount12)
                        {
                            if (SW.SWGridCheckReapted(GrdWork, FrmView.listvar, 2))
                            {
                                RowCount1 = GrdWork.RowCount;
                                GrdWork.Rows.Add();
                                GrdWork.Rows[RowCount1 - 1].Cells[2].Value = FrmView.listvar;
                                GrdWork.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show(" Code Already Exist", SW.strCompanyName);
                            }

                        }
                        else
                        {
                            GrdWork.CurrentRow.Cells[2].Value = FrmView.listvar;
                            GrdWork.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                            // GrdWorkHead.CurrentCell = GrdWorkHead.Rows.Cells[13];
                        }

                        break;

                    case "Supplier":
                        int RowCount2 = GrdWork.RowCount;
                        //if ((GrdWork.CurrentCell.RowIndex + 1) == RowCount2)
                        //{
                            if (SW.SWGridCheckReapted(GrdWork, FrmView.listvar, 0))
                            {
                                RowCount1 = GrdWork.RowCount;
                                GrdWork.Rows.Add();
                                GrdWork.Rows[RowCount2 - 1].Cells[0].Value = FrmView.listvar;
                                GrdWork.Rows[RowCount2 - 1].Cells[1].Value = FrmView.ListSubVar;
                            }
                            //else
                            //{
                            //    MessageBox.Show(" Code Already Exist", SW.strCompanyName);
                            //}

                        //}
                        else
                        {
                            GrdWork.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdWork.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdWork.CurrentCell = GrdWork.CurrentRow.Cells[2];
                        }
                        break;
                    case "Slno":
                        TxtSearch.Text = FrmView.listvar;
                        break;
                    case "RevNoRpt":
                        txtGrpCodeSrch.Text = FrmView.listvar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void calculateTotal()
        {
            if (GrdWork.Rows.Count > 0)
            {
                //  double Amount = 0;
                for (int i = 0; i < GrdWork.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdWork.Rows[i].Cells[4].Value) == "" || Convert.ToString(GrdWork.Rows[i].Cells[4].Value) == "null")
                    {
                        GrdWork.Rows[i].Cells[4].Value = "0.00";
                    }
                    if (Convert.ToString(GrdWork.Rows[i].Cells[5].Value) == "" || Convert.ToString(GrdWork.Rows[i].Cells[5].Value) == "null")
                    {
                        GrdWork.Rows[i].Cells[5].Value = "0.00";
                    }
                    GrdWork.Rows[i].Cells[6].Value = Convert.ToString(Convert.ToDouble(GrdWork.Rows[i].Cells[4].Value) * Convert.ToDouble(GrdWork.Rows[i].Cells[5].Value));
                    // Amount = Amount + Convert.ToDouble(GrdWork.Rows[i].Cells[5].Value);
                }
                //int k = GrdCustSupplies.Rows.Count - 1;
                //Suppqty = Suppqty / k;
                //txtCost.Text = Convert.ToString(Amount);
            }

        }

        private void GrdWork_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdWork.CurrentCell.ColumnIndex == 8)
            {
                Callsearch("CostHead");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 10)
            {
                Callsearch("Department");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Supplier");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 2)
            {
                Callsearch("Item");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
        }

        private void GrdWork_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdWork.CurrentCell.ColumnIndex == 8)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CostHead");
                    FrmView FrmV = new FrmView(this, "Expense");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 10)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    FrmView FrmV = new FrmView(this, "Expense");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 0)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    FrmView FrmV = new FrmView(this, "Expense");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void GrdWork_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdWork.CurrentCell.ColumnIndex == 8)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostHead");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 10)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (GrdWork.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void GrdWork_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            calculateTotal();
        }

        private void GrdWork_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            calculateTotal();
        }

        private void GrdWork_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdWork);
        }

        private void GrdWork_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdWork);
        }

        private void frmAccountsExpense_Load(object sender, EventArgs e)
        {
            CodeGen();
            FillGrid();
            SW.SWGridColor(GrdWork);
            SW.SWGridColor(GrdEWork);
        }

        private void TxtSearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdEWork.Rows.Clear();
                DataTable Dtbank1 = new DataTable();
                dt = BL.ExpenseAccount("Search", Dtbank1, "", CmpMonth.Text, TxtYear.Text, TxtSearch.Text, TxtRevDate.Text);
                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEWork.Rows.Add();
                    GrdEWork.Rows[i].Cells[0].Value = dt.Rows[i]["Slno"].ToString();
                    GrdEWork.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["Sldate"]).ToString("dd/MM/yyyy");

                }
                SW.SWRowHeaderNo(GrdEWork);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSearch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Slno");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
            FrmV.Show(this);

        }

        private void TxtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Slno");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Slno");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void GrdEWork_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEWork.CurrentCell.ColumnIndex == 2)
                    {
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";

                        TxtRevno.Text = Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value);
                        BtnSubmit.Text = "&Update";
                        CmpMonth.Enabled = false;
                        DisplayHdTable(Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value), "SelectDt");
                        TblCtrlExpense.SelectedTab = Add;

                    }
                    else if (GrdEWork.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Delete";
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.ExpenseAccount("Delete", DeleteDtData, "", CmpMonth.Text, TxtYear.Text, Convert.ToString(GrdEWork.CurrentRow.Cells[0].Value), TxtRevDate.Text);

                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            BtnSubmit.Enabled = true;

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

        public void DisplayDtTable(String group, String FlagType)
        {
            try
            {

                GrdWork.Rows.Clear();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.ExpenseAccount("DisplayDt", Selectdt, "", CmpMonth.Text, TxtYear.Text, group, TxtRevDate.Text);

                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdWork.Rows.Add();
                        GrdWork.Rows[i].Cells[0].Value = ds.Rows[i]["PartyCode"].ToString();
                        GrdWork.Rows[i].Cells[1].Value = SW.SWGet_Name("CustomerName", "ViwAllVendors", "CustomerCode", ds.Rows[i]["PartyCode"].ToString());
                        GrdWork.Rows[i].Cells[2].Value = ds.Rows[i]["ItemCode"].ToString();
                        GrdWork.Rows[i].Cells[3].Value = ds.Rows[i]["ItemDesc"].ToString();
                        GrdWork.Rows[i].Cells[4].Value = ds.Rows[i]["Qty"].ToString();
                        GrdWork.Rows[i].Cells[5].Value = ds.Rows[i]["UnitRate"].ToString();
                        GrdWork.Rows[i].Cells[6].Value = ds.Rows[i]["TotalCost"].ToString();
                        GrdWork.Rows[i].Cells[7].Value = ds.Rows[i]["CostingHeadCode"].ToString();
                        GrdWork.Rows[i].Cells[8].Value = SW.SWGet_Name("Subgroup_name", "tbl_subgroup", "Subgroup_code", ds.Rows[i]["CostingHeadCode"].ToString());
                        GrdWork.Rows[i].Cells[9].Value = ds.Rows[i]["DepartmentCode"].ToString();
                        GrdWork.Rows[i].Cells[10].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", ds.Rows[i]["DepartmentCode"].ToString());
                        calculateTotal();
                    }
                    SW.SWRowHeaderNo(GrdWork);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHdTable(String group, String FlagType)
        {
            DataTable ds1 = new DataTable();
            DataTable Selectdt1 = new DataTable();
            ds1 = BL.ExpenseAccount("DisplayHD", Selectdt1, "", CmpMonth.Text, TxtYear.Text, group, TxtRevDate.Text);

            int row = ds1.Rows.Count;
            if (row > 0)
            {
                CmpMonth.Text = ds1.Rows[0]["schmonth"].ToString();
                TxtYear.Text = ds1.Rows[0]["schyear"].ToString();
                TxtRevDate.Text = Convert.ToDateTime(ds1.Rows[0]["Sldate"]).ToString("dd/MM/yyyy");
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSearch.Clear();
            FillGrid();
        }

        private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        {
            Help.Visible = true;
        }

        private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        {
            Help.Visible = false;
        }

        private void txtGrpCodeSrch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RevNoRpt");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
            FrmV.Show(this);

        }

        private void txtGrpCodeSrch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RevNoRpt");
                FrmView FrmV = new FrmView(this, "Expense");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void txtGrpCodeSrch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RevNoRpt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Expense");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRCustomer.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.ExpenseAccount("AccExpRpt", dtL1, "", CmpMonth.Text, TxtYear.Text, txtGrpCodeSrch.Text, TxtRevDate.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRCustomer.Rows.Add();
                    GrdRCustomer[i, 1] = dt.Rows[i - 1]["Slno"].ToString();
                    GrdRCustomer[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["Sldate"]).ToString("dd/MM/yyyy");
                    GrdRCustomer[i, 3] = dt.Rows[i - 1]["schmonth"].ToString();
                    GrdRCustomer[i, 4] = dt.Rows[i - 1]["schyear"].ToString();
                    GrdRCustomer[i, 5] = dt.Rows[i - 1]["PartyCode"].ToString();
                    GrdRCustomer[i, 6] = SW.SWGet_Name("CustomerName", "viwallvendors", "CustomerCode", dt.Rows[i - 1]["PartyCode"].ToString());
                    GrdRCustomer[i, 7] = dt.Rows[i - 1]["Itemcode"].ToString();
                    GrdRCustomer[i, 8] = dt.Rows[i - 1]["Itemdesc"].ToString();
                    GrdRCustomer[i, 9] = dt.Rows[i - 1]["Qty"].ToString();
                    GrdRCustomer[i, 10] = dt.Rows[i - 1]["UnitRate"].ToString();
                    GrdRCustomer[i, 11] = dt.Rows[i - 1]["TotalCost"].ToString();
                    GrdRCustomer[i, 12] = dt.Rows[i - 1]["CostingHeadCode"].ToString();
                    GrdRCustomer[i, 13] = SW.SWGet_Name("Subgroup_name", "tbl_subgroup", "Subgroup_code", dt.Rows[i - 1]["CostingHeadCode"].ToString());
                    GrdRCustomer[i, 14] = dt.Rows[i - 1]["DepartmentCode"].ToString();
                    GrdRCustomer[i, 15] = SW.SWGet_Name("DepartmentName", "Tbl_Departmentmaster", "DepartmentCode", dt.Rows[i - 1]["DepartmentCode"].ToString());
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRCustomer);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRCustomer.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtGrpCodeSrch.Clear();
            GrdRCustomer.Rows.Count = 1;
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }
    }
}
