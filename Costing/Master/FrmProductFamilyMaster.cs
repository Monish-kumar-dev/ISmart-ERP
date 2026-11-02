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
    public partial class FrmProductFamilyMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();

        public FrmProductFamilyMaster()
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

        private void FrmProductFamilyMaster_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdFamily);
                SW.SWRowHeaderNo(GrdFamily);
                SW.SWGridColor(GrdEditGroup);
                SW.SWRowHeaderNo(GrdEditGroup);
                SW.SetFunctionalrights("Costing", "Product Family");
                StrAction = "Save";
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                if (TxtGroupCode.Text == "")
                {
                    MessageBox.Show("Group Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtGroupCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdFamily))
                        {

                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                //Codegen();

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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertPrdFamily(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertPrdFamily(StrFlagtype);
            }
        }

        private void InsertPrdFamily(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Sno", typeof(string)));
            DtData.Columns.Add(new DataColumn("FamilyCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("FamilyName", typeof(string)));

            for (int i = 0; i < GrdFamily.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["FamilyCode"] = Convert.ToString(GrdFamily.Rows[i].Cells[0].Value);
                DRow["FamilyName"] = Convert.ToString(GrdFamily.Rows[i].Cells[1].Value);
                DRow["Sno"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.InsertPrdFamily("I", DtAllocate, TxtGroupCode.Text, MdlAuto.StrUserName, 1, 1);
            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.InsertPrdFamily("U", DtAllocate, TxtGroupCode.Text, MdlAuto.StrUserName, 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdFamily.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Product Family");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                //SW.SWFormButtonStatus(this, "Save");               
                FillGrid();
                DtData.Rows.Clear();
                BtnSubmit.Enabled = true;
                TxtGroupCode.Enabled = true;
                txtGroupName.Enabled = true;
            }
        }
        private void FillGrid()
        {
            DataTable db = new DataTable();
            GrdEditGroup.Rows.Clear();
            dt = BL.InsertPrdFamily("s", db, TxtGroupCode.Text, MdlAuto.StrUserName, 0, 0);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEditGroup.Rows.Add();
                    GrdEditGroup.Rows[i].Cells[0].Value = dt.Rows[i]["GroupCode"].ToString();
                    GrdEditGroup.Rows[i].Cells[1].Value = dt.Rows[i]["GroupName"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditGroup);
            }
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdFamily.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        GrdFamily.Rows.Clear();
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

        private void textBox2_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtEGroup.Text != "")
                {
                    GrdEditGroup.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.InsertPrdFamily("S1", selectDtData, txtEGroup.Text, SWOT_MFG.MdlAuto.StrUserName, 1, 1);
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdEditGroup.Rows.Add();
                            GrdEditGroup.Rows[i].Cells[0].Value = selectDtData.Rows[i]["GrpCode"].ToString();
                            GrdEditGroup.Rows[i].Cells[1].Value = selectDtData.Rows[i]["GrpName"].ToString();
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Group":
                        SW.SWComSearch("select distinct CustomerGroupCode,CustomerGroupName from Tbl_CustomerGroupMaster ", "Group", "CustomerGroupCode", "CustomerGroupName", this, "", "Group Code", "Group Name", "Desc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EditGroup":
                        SW.SWComSearch("Select distinct a.GrpCode,b.CustomerGroupName from Tbl_ProductFamily a,Tbl_CustomerGroupMaster b where a.GrpCode=b.CustomerGroupCode", "EditGroup", "a.GrpCode", "b.CustomerGroupName", this, "where", "Group Code", "Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "RptGroup":
                        SW.SWComSearch("Select distinct a.GrpCode,b.CustomerGroupName from Tbl_ProductFamily a,Tbl_CustomerGroupMaster b where a.GrpCode=b.CustomerGroupCode", "RptGroup", "a.GrpCode", "b.CustomerGroupName", this, "where", "Group Code", "Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Group":
                        TxtGroupCode.Text = FrmView.listvar;
                        txtGroupName.Text = FrmView.ListSubVar;
                        break;

                    case "EditGroup":
                        txtEGroup.Text = FrmView.listvar;
                        break;

                    case "RptGroup":
                        txtGrpCodeSrch.Text = FrmView.listvar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void txtEGroup_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            FrmView FrmV = new FrmView(this, "PrdFamily");
            FrmV.Show(this);
        }

        private void txtEGroup_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                FrmView FrmV = new FrmView(this, "PrdFamily");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void txtEGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PrdFamily");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtGroupCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Group");
            FrmView FrmV = new FrmView(this, "PrdFamily");
            FrmV.Show(this);
        }

        private void TxtGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Group");
                FrmView FrmV = new FrmView(this, "PrdFamily");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

        }

        private void TxtGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Group");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PrdFamily");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtEGroup.Clear();
        }

        private void GrdEditGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEditGroup.CurrentCell.ColumnIndex == 2)
                    {
                        //FrmCaliEntry_Activated("", e);
                        SW.SetFunctionalrights("Costing", "Product Family");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtGroupCode.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value);

                        txtGroupName.Text = Convert.ToString(GrdEditGroup.CurrentRow.Cells[1].Value);

                        DisplayDtTable(Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), "SelectDt");
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;

                        TxtGroupCode.Enabled = false;
                        txtGroupName.Enabled = false;


                    }
                    else if (GrdEditGroup.CurrentCell.ColumnIndex == 3)
                    {

                        StrAction = "Delete";
                        SW.SetFunctionalrights("Costing", "Product Family");
                        //TxtRevNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.InsertPrdFamily("D", DeleteDtData, Convert.ToString(GrdEditGroup.CurrentRow.Cells[0].Value), MdlAuto.StrUserName, 0, 0);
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

                GrdFamily.Rows.Clear();

                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.InsertPrdFamily("S1", Selectdt, group, "", 0, 0);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdFamily.Rows.Add();
                        GrdFamily.Rows[i].Cells[0].Value = ds.Rows[i]["FamilyCode"].ToString();
                        GrdFamily.Rows[i].Cells[1].Value = ds.Rows[i]["FamilyName"].ToString();

                    }
                    SW.SWRowHeaderNo(GrdFamily);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFamily_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWRowHeaderNo(GrdFamily);
            //SW1.SpaceValidate(GrdFamily, e);
            //SW1.charValidate(GrdFamily, e);

        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Product Family");
                StrAction = "Save";
                GrdFamily.Rows.Clear();
                BtnSubmit.Text = "&Submit";
                TxtGroupCode.Enabled = true;
                txtGroupName.Enabled = true;
            }
        }
        private void GrdFamily_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            else
            {
                e.SuppressKeyPress = false;
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdFamily);
                SW.SWRowHeaderNo(GrdFamily);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdFamily.Rows.Insert(GrdFamily.CurrentRow.Index, DataGrid);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdFamily, 0, 13);
            }
        }

        private void GrdFamily_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdFamily);
        }

        private void GrdFamily_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdFamily);
        }

        private void txtGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(txtGroupName, e);
            SW1.charValidate(txtGroupName, e);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdRCustomer.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.InsertOPERATIONMASTER("ProductFamilyProcess", dt, txtGrpCodeSrch.Text, "", MdlAuto.StrUserName, 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    GrdRCustomer.Rows.Add();
                    GrdRCustomer[i, 1] = dt.Rows[i - 1]["GrpCode"].ToString();
                    GrdRCustomer[i, 2] = dt.Rows[i - 1]["GrpName"].ToString();
                    GrdRCustomer[i, 3] = dt.Rows[i - 1]["FamilyCode"].ToString();
                    GrdRCustomer[i, 4] = dt.Rows[i - 1]["FamilyName"].ToString();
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

        private void txtGrpCodeSrch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RptGroup");
                FrmView FrmV = new FrmView(this, "PrdFamily");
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
                Callsearch("RptGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PrdFamily");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void txtGrpCodeSrch_Click(object sender, EventArgs e)
        {
            Callsearch("RptGroup");
            FrmView FrmV = new FrmView(this, "PrdFamily");
            FrmV.Show(this);
        }

        private void txtGrpCodeSrch_Enter(object sender, EventArgs e)
        {
            Help.Visible = true;
        }

        private void txtGrpCodeSrch_Leave(object sender, EventArgs e)
        {
            Help.Visible = false;
        }

        private void GrdFamily_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void FrmProductFamilyMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Costing", "Product Family");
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
    }
}
