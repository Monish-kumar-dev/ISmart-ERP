using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmToolSetup : Form
    {
        String StrAction, ErrorResult;
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();

        public frmToolSetup()
        {
            InitializeComponent();
        }

        private void frmToolSetup_Load(object sender, EventArgs e)
        {
            //ToolGrid
            SW.SWGridColor(ToolGrid);
            SW.SWGridColor(GrdEditGroup);
            SW.SetFunctionalrights("Costing", "Tool setup Standards");
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
        }

        public void ShowRec()
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CustItemMap":

                    break;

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
                if (SW.SWGridValidate(ToolGrid))
                {
                    if (SW.ValidateForm(this))
                    {
                        for (int i = 0; i < ToolGrid.Rows.Count - 1; i++)
                        {
                            if (Convert.ToDouble(ToolGrid.Rows[i].Cells[5].Value) > 100)
                            {
                                MessageBox.Show("Percentage should not be greater than 100");
                                ToolGrid.Rows[i].Cells[5].Value = 0;
                                return;
                            }
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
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
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sno", typeof(string)));
            DtData.Columns.Add(new DataColumn("machinecode", typeof(string)));
            DtData.Columns.Add(new DataColumn("machinename", typeof(string)));
            DtData.Columns.Add(new DataColumn("machineCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("machineArea", typeof(string)));
            DtData.Columns.Add(new DataColumn("machineRent", typeof(string)));
            DtData.Columns.Add(new DataColumn("Maintainper", typeof(string)));
            DtData.Columns.Add(new DataColumn("capacity", typeof(string)));
            DtData.Columns.Add(new DataColumn("presstype", typeof(string)));
            DtData.Columns.Add(new DataColumn("Make", typeof(string)));
            DtData.Columns.Add(new DataColumn("Setup", typeof(string)));
            DtData.Columns.Add(new DataColumn("Removal", typeof(string)));
            DtData.Columns.Add(new DataColumn("CreatedBy", typeof(string)));

            for (int i = 0; i < ToolGrid.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["machinecode"] = Convert.ToString(ToolGrid.Rows[i].Cells[0].Value);
                DRow["machinename"] = Convert.ToString(ToolGrid.Rows[i].Cells[1].Value);
                DRow["machineCost"] = Convert.ToString(ToolGrid.Rows[i].Cells[2].Value);
                DRow["machineArea"] = Convert.ToString(ToolGrid.Rows[i].Cells[3].Value);
                DRow["machineRent"] = Convert.ToString(ToolGrid.Rows[i].Cells[4].Value);
                DRow["Maintainper"] = Convert.ToString(ToolGrid.Rows[i].Cells[5].Value);
                DRow["capacity"] = Convert.ToString(ToolGrid.Rows[i].Cells[6].Value);
                DRow["presstype"] = Convert.ToString(ToolGrid.Rows[i].Cells[7].Value);
                DRow["Make"] = Convert.ToString(ToolGrid.Rows[i].Cells[8].Value);
                DRow["Setup"] = Convert.ToString(ToolGrid.Rows[i].Cells[9].Value);
                DRow["Removal"] = Convert.ToString(ToolGrid.Rows[i].Cells[10].Value);
                DRow["CreatedBy"] = "";//Convert.ToString(Session["UserID"]);
                DRow["Sno"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.insertPressData("I", DtAllocate, "", 1, 1);
                //MessageBox.Show("Saved Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.insertPressData("U", DtAllocate, Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Tool setup Standards");
                StrAction = "Save";
                ToolGrid.Rows.Clear();
                BtnSubmit.Text = "&Submit";
                FillGrid();
                DtData.Rows.Clear();
                BtnSubmit.Enabled = true;
            }
        }
        private void FillGrid()
        {
            DataTable db = new DataTable();
            GrdEditGroup.Rows.Clear();
            dt = BL.insertPressData("S", db, "", 0, 0);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEditGroup.Rows.Add();
                    GrdEditGroup.Rows[i].Cells[0].Value = dt.Rows[i]["machinecode"].ToString();
                    GrdEditGroup.Rows[i].Cells[1].Value = dt.Rows[i]["machinename"].ToString();
                    GrdEditGroup.Rows[i].Cells[2].Value = dt.Rows[i]["capacity"].ToString();
                    GrdEditGroup.Rows[i].Cells[3].Value = dt.Rows[i]["presstype"].ToString();
                    GrdEditGroup.Rows[i].Cells[4].Value = dt.Rows[i]["Make"].ToString();
                    GrdEditGroup.Rows[i].Cells[5].Value = dt.Rows[i]["Setup"].ToString();
                    GrdEditGroup.Rows[i].Cells[6].Value = dt.Rows[i]["Removal"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditGroup);
            }
        }
        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Costing", "Tool setup Standards");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    ToolGrid.Rows.Clear();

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

        private void TblToolMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblToolMaster.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    ToolGrid.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        ToolGrid.Rows.Clear();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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

        private void GrdEditGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEditGroup.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Costing", "Tool setup Standards");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        DisplayDtTable(Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), "SelectDt");
                        TblToolMaster.SelectedTab = Add;
                    }

                    else if (GrdEditGroup.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Costing", "Tool setup Standards");
                        StrAction = "Delete";

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.insertPressData("D", DeleteDtData, Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), 1, 1);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                                Txtsearch.Clear();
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
                ToolGrid.Rows.Clear();

                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();

                ds = BL.insertPressData("SE", Selectdt, Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        ToolGrid.Rows.Add();
                        ToolGrid.Rows[i].Cells[0].Value = ds.Rows[i]["machinecode"].ToString();
                        ToolGrid.Rows[i].Cells[1].Value = ds.Rows[i]["machinename"].ToString();
                        ToolGrid.Rows[i].Cells[2].Value = ds.Rows[i]["machineCost"].ToString();
                        ToolGrid.Rows[i].Cells[3].Value = ds.Rows[i]["machineArea"].ToString();
                        ToolGrid.Rows[i].Cells[4].Value = ds.Rows[i]["machineRent"].ToString();
                        ToolGrid.Rows[i].Cells[5].Value = ds.Rows[i]["Maintainper"].ToString();
                        ToolGrid.Rows[i].Cells[6].Value = ds.Rows[i]["capacity"].ToString();
                        ToolGrid.Rows[i].Cells[7].Value = ds.Rows[i]["presstype"].ToString();
                        ToolGrid.Rows[i].Cells[8].Value = ds.Rows[i]["Make"].ToString();
                        ToolGrid.Rows[i].Cells[9].Value = ds.Rows[i]["Setup"].ToString();
                        ToolGrid.Rows[i].Cells[10].Value = ds.Rows[i]["Removal"].ToString();
                    }
                    SW.SWRowHeaderNo(ToolGrid);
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
                FillGrid();
                Txtsearch.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void ToolGrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(ToolGrid);
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Search":
                    SW.SWComSearch("select machinecode, machinename from  tbl_pressdata ", "Search", "Machinecode", "Machinename", this, "", "Machine code", "Machine name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ToolProcess":
                    SW.SWComSearch("select machinecode, machinename from  tbl_pressdata ", "ToolProcess", "Machinecode", "Machinename", this, "", "Machine code", "Machine name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void txtSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Search");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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


        private void txtSearch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Search");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
                FrmV.ShowDialog(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Search");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Search":
                    Txtsearch.Text = FrmView.listvar;
                    break;

                case "ToolProcess":
                    txtMachineCode.Text = FrmView.listvar;
                    break;
            }
        }
        private void BtnSearch_Click(object sender, EventArgs e)
        {

            try
            {
                DataTable dtselect = new DataTable();
                DataTable DtSearch = new DataTable();
                DtSearch = BL.insertPressData("SE", dtselect, Txtsearch.Text, 1, 1);
                GrdEditGroup.Rows.Clear();
                for (int i = 0; i < DtSearch.Rows.Count; i++)
                {
                    GrdEditGroup.Rows.Add();
                    GrdEditGroup.Rows[i].Cells[0].Value = DtSearch.Rows[i]["machinecode"].ToString();
                    GrdEditGroup.Rows[i].Cells[1].Value = DtSearch.Rows[i]["machinename"].ToString();
                    GrdEditGroup.Rows[i].Cells[2].Value = DtSearch.Rows[i]["capacity"].ToString();
                    GrdEditGroup.Rows[i].Cells[3].Value = DtSearch.Rows[i]["presstype"].ToString();
                    GrdEditGroup.Rows[i].Cells[4].Value = DtSearch.Rows[i]["Make"].ToString();
                    GrdEditGroup.Rows[i].Cells[5].Value = DtSearch.Rows[i]["Setup"].ToString();
                    GrdEditGroup.Rows[i].Cells[6].Value = DtSearch.Rows[i]["Removal"].ToString();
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

        private void Txtsearch_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {

                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.insertPressData("SE", selectDtData, Txtsearch.Text, 1, 1);
                    GrdEditGroup.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdEditGroup.Rows.Add();
                            GrdEditGroup.Rows[i].Cells[0].Value = selectDtData.Rows[i]["machinecode"].ToString();
                            GrdEditGroup.Rows[i].Cells[1].Value = selectDtData.Rows[i]["machinename"].ToString();
                            GrdEditGroup.Rows[i].Cells[2].Value = selectDtData.Rows[i]["capacity"].ToString();
                            GrdEditGroup.Rows[i].Cells[3].Value = selectDtData.Rows[i]["presstype"].ToString();
                            GrdEditGroup.Rows[i].Cells[4].Value = selectDtData.Rows[i]["Make"].ToString();
                            GrdEditGroup.Rows[i].Cells[5].Value = selectDtData.Rows[i]["Setup"].ToString();
                            GrdEditGroup.Rows[i].Cells[6].Value = selectDtData.Rows[i]["Removal"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdEditGroup);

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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRToolSetup.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.insertPressData("ToolProcess", dt, txtMachineCode.Text, 1, 1);

            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRToolSetup.Rows.Add();
                    GrdRToolSetup[i, 1] = dt.Rows[i - 1]["machinecode"].ToString();
                    GrdRToolSetup[i, 2] = dt.Rows[i - 1]["machinename"].ToString();
                    GrdRToolSetup[i, 3] = dt.Rows[i - 1]["machineCost"].ToString();
                    GrdRToolSetup[i, 4] = dt.Rows[i - 1]["machineArea"].ToString();
                    GrdRToolSetup[i, 5] = dt.Rows[i - 1]["machineRent"].ToString();
                    GrdRToolSetup[i, 6] = dt.Rows[i - 1]["Maintainper"].ToString();
                    GrdRToolSetup[i, 7] = dt.Rows[i - 1]["capacity"].ToString();
                    GrdRToolSetup[i, 8] = dt.Rows[i - 1]["presstype"].ToString();
                    GrdRToolSetup[i, 9] = dt.Rows[i - 1]["Make"].ToString();
                    GrdRToolSetup[i, 10] = dt.Rows[i - 1]["Setup"].ToString();
                    GrdRToolSetup[i, 11] = dt.Rows[i - 1]["Removal"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(GrdRToolSetup);
            }
        }

        private void txtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToolProcess");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
            FrmV.ShowDialog(this);
        }

        private void txtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ToolProcess");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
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

        private void txtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToolProcess");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "frmToolSetup");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtMachineCode_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void txtMachineCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRToolSetup.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtMachineCode.Clear();
            GrdRToolSetup.Rows.Count = 1;
        }

        private void ToolGrid_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            //if (ToolGrid.CurrentCell.ColumnIndex == 5)
            //{


            //    if (Convert.ToDouble(ToolGrid.CurrentRow.Cells[5].Value) > 100)
            //        {
            //            MessageBox.Show("Percentage should not be greater than 100");
            //            ToolGrid.CurrentRow.Cells[5].Value = 0;
            //            return;
            //        }

            //}

        }
    }
}
