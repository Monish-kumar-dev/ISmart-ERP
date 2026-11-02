using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmDepreciationMap : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
        public FrmDepreciationMap()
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


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                // DeleteTable();
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                //  DeleteTable();
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(string FlagType)
        {
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtCategory.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CategoryName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Percentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpeningValue", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpeningDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdCash.RowCount - 1; i++)
            {
               
                DRow = DtData.NewRow();
                DRow["CategoryName"] = Convert.ToString(com);
                DRow["Percentage"] = Convert.ToString(TxtPerCentage .Text );
                DRow["AccountCode"] = Convert.ToString(GrdCash.Rows[i].Cells[0].Value);
                DRow["AccountName"] = Convert.ToString(GrdCash.Rows[i].Cells[1].Value);
                DRow["OpeningValue"] = Convert.ToString(GrdCash.Rows[i].Cells[2].Value);
                DRow["OpeningDate"] = Convert.ToDateTime(GrdCash.Rows[i].Cells[3].Value).ToString("dd/MM/yyyy");
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] =(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
           
                dt = BL.DepreciationMaster( DtAllocate, FlagType);
           

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Depreciation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCategory.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectDepreciationMaster("", "", "CateNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                DtSelect = BL.SelectDepreciationMaster("", "", "PercentageAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                    GrdCash.Rows.Clear();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Accounts", "Depreciation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdCash.Rows.Clear();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtCategory.Clear();
                GrdSCashBank.Rows.Clear();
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


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Depreciation":
                    SW.SWComSearch("select distinct CategoryName,Percentage from Tbl_DepreciationMaster", "Depreciation", "CategoryName", "Percentage", this, "", "Category Name", "Percentage", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Account":
                    SW.SWComSearch("select distinct AccCode ,AccName ,OpenBal ,OpenDate  from Tbl_Account WHERE AccHead='TANGIBLE ASSETS' And AccCode Not In(select AccountCode from Tbl_DepreciationMaster) ", "Account", "AccCode", "AccName", this, "WHERE", "Account Code", "Account Name", "Asc", "OpenBal", "Opening Value", "OpenDate", "Opening Date", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Depreciation":
                    TxtSAccountType.Text = FrmView.listvar;

                    break;
                case "Account":
                    int RowCount = GrdCash.RowCount;
                    if ((GrdCash.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdCash, FrmView.listvar, 0))
                        {
                            RowCount = GrdCash.RowCount;
                            GrdCash.Rows.Add();
                            GrdCash.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdCash.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdCash.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdCash.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(FrmView.ListSubVar2);
                            GrdCash.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdCash.CurrentCell = GrdCash.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdCash, FrmView.listvar, 0))
                        {
                            GrdCash.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdCash.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdCash.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdCash.CurrentRow.Cells[3].Value = Convert.ToDateTime(FrmView.ListSubVar2);
                            GrdCash.CurrentRow.Cells[2].Selected = true;
                            GrdCash.CurrentCell = GrdCash.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }
        private void FillGrid()
        {
            GrdSCashBank.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.SelectDepreciationMaster("","","FillGrid");        
            if (dtf.Rows.Count>0)
            {
                for(int i=0; i<dtf.Rows.Count;i++)
                {
                    GrdSCashBank.Rows.Add();

                    GrdSCashBank.Rows[i].Cells[0].Value = dtf.Rows[i]["CategoryName"].ToString();
                    GrdSCashBank.Rows[i].Cells[1].Value = dtf.Rows[i]["Percentage"].ToString();                  
                }
            }
        }

        public void DisplayDtTable(String Type)
        {
            GrdCash.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            string SCategoryName = Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value);
            string Percentage = Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value);
            DataTable dtdisp = new DataTable();
            dtdisp = BL.SelectDepreciationMaster(SCategoryName, Percentage, "SelectDt");
            if (dtdisp.Rows.Count>0)
            {
                GrdCash.Rows.Clear();
                for (int i = 0; i < dtdisp.Rows.Count; i++)
                {
                    GrdCash.Rows.Add();
                    GrdCash.Rows[i].Cells[0].Value = dtdisp.Rows[i]["AccountCode"].ToString();
                    GrdCash.Rows[i].Cells[1].Value = dtdisp.Rows[i]["AccountName"].ToString();
                    GrdCash.Rows[i].Cells[2].Value = dtdisp.Rows[i]["OpeningValue"].ToString();
                    GrdCash.Rows[i].Cells[3].Value = Convert.ToDateTime(dtdisp.Rows[i]["OpeningDate"].ToString()).ToString("dd/MM/yyyy");
                }
            }

        }

        private void TxtSAccountType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Depreciation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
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

        private void TxtSAccountType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Depreciation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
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

        private void TxtSAccountType_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSAccountType, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccountType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Depreciation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                    FrmV.ShowDialog(this);
                    // e.Handled = true;
                }
                // e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccountType_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashBank_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCash);
                SW.SWGridColor(GrdSCashBank);
                SW.SWRowHeaderNo(GrdCash);
                SW.SWRowHeaderNo(GrdSCashBank);
                SW.SetFunctionalrights("Accounts", "Depreciation");
                StrAction = "Save";
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");

                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectDepreciationMaster("","","CateNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                DtSelect = BL.SelectDepreciationMaster("", "", "PercentageAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                TxtCategory.Focus();
                //*****//
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCashBank_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCashBank.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "Depreciation");
                        //FrmCashBank_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Receipt = Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value);
                        TxtPerCentage.Text = Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value);
                        TxtCategory.Text = Receipt;
                        DisplayDtTable("SelectDt");
                        TpCash.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCashBank.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Depreciation");
                        //FrmCashBank_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDepreciationMaster(Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value), Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                //***Auto Complete
                                DataTable DtSelect = new DataTable();
                                DtSelect = BL.SelectDepreciationMaster("", "", "CateNameAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                                DtSelect = BL.SelectDepreciationMaster("", "", "PercentageAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtCategory, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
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

        private void GrdCash_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCash, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCash.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                        FrmV.Show(this);
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdCash);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCash.Rows.Insert(GrdCash.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCash);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCash_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
        }

        private void TpCash_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpCash.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Depreciation");
                    SW.SWCntrlsClear(this);
                    GrdSCashBank.Rows.Clear();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdCash.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSAccountType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSAccountType.Text != "")
                {
                    con = SW.SwotConnection();
                    DataTable dtt = new DataTable();
                    dtt = BL.SelectDepreciationMaster(TxtSAccountType.Text, "", "TextChanged");
                    GrdSCashBank.Rows.Clear();
                    if (dtt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtt.Rows.Count; i++)
                        {
                            GrdSCashBank.Rows.Add();
                            GrdSCashBank.Rows[i].Cells[0].Value = dtt.Rows[i]["CategoryName"].ToString();
                            GrdSCashBank.Rows[i].Cells[1].Value = dtt.Rows[i]["Percentage"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashBank_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashBank_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Depreciation");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCash_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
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



        private void FrmCashBank_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation Mapping", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation Mapping", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtPerCentage_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtPerCentage.Text, e);
            //if (StrAction == "Update")
            //{
            //    e.Handled = true;
            //}
        }

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (StrAction == "Update")
            //{
            //    e.Handled = true;
            //}
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void GrdCash_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                        FrmV.Show(this);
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

        private void GrdCash_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0 || GrdCash.CurrentCell.ColumnIndex == 3)
                {
                    LblGrdF1Help.Visible = true;
                }
                else
                {
                    LblGrdF1Help.Visible = false;
                }
                if (Convert.ToString(GrdCash.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdCash.CurrentRow.Cells[0].Value) == null)
                {
                    GrdCash.CurrentRow.Cells[0].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[1].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[3].ReadOnly = true;
                 
                }
                else
                {
                    GrdCash.CurrentRow.Cells[0].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[1].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[3].ReadOnly = true;
                   
                }
                if (StrAction == "Update")
                {
                    GrdCash.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[3].ReadOnly = true;
                }

                LblRowInsert.Visible = true;
                if (GrdCash.RowCount > 1)
                {
                    LblDeleteF2.Visible = true;
                }
                else
                {
                    LblDeleteF2.Visible = false;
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

        private void GrdCash_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCategory_Validated(object sender, EventArgs e)
        {
            if (TxtCategory.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("Tbl_DepreciationMaster", "CategoryName", TxtCategory.Text) == false)
                    {
                        TxtCategory.Text = "";
                        TxtCategory.Focus();
                    }
                }
            }
        }

        private void TxtPerCentage_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPerCentage.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtPerCentage.Text)))
                    {
                        TxtPerCentage.Text = "";
                        //TxtCessPer1.Text = "";
                        TxtPerCentage.Focus();
                    }
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
                }

        private void GrdCash_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCash);
        }

        private void GrdCash_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCash);
        }

        private void GrdSCashBank_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
               SW.SWRowHeaderNo(GrdSCashBank);
        }

        private void GrdSCashBank_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
               SW.SWRowHeaderNo(GrdSCashBank);
        }

        private void GrdCash_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdCash_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                    FrmV.Show(this);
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

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpCash, e);
            base.OnKeyDown(e);

        }


        }

     
            }
        
    


