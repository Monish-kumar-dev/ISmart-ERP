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
    public partial class FrmCashBank : Form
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
        //SqlCommand cmd;
        //SqlDataReader TheReader;

        public FrmCashBank()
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
           for (int i = 0; i < GrdCash.RowCount - 1; i++)
            {
                dt = BL.CashMaster(CmbAccountType.Text, Convert.ToString(GrdCash.Rows[i].Cells[0].Value),
                    Convert.ToString(GrdCash.Rows[i].Cells[1].Value), Convert.ToString(GrdCash.Rows[i].Cells[2].Value),
                    Convert.ToString(GrdCash.Rows[i].Cells[4].Value), Convert.ToString(GrdCash.Rows[i].Cells[5].Value),
                    Convert.ToString(GrdCash.Rows[i].Cells[6].Value), Convert.ToString(GrdCash.Rows[i].Cells[7].Value),
                    Convert.ToString(GrdCash.Rows[i].Cells[8].Value), SWOT_MFG.MdlAuto.StrUserName, 
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Convert.ToInt16(i + 1), FlagType);
            }

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Cash Bank");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbAccountType.Focus();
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
                }
                GrdCash.Rows.Clear();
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
                    SW.SetFunctionalrights("Accounts", "Cash Bank");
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
                TxtSAccountType.Clear();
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
                case "Cash":
                    SW.SWComSearch("select distinct A.Account,A.AccCode,B.AccName from Tbl_CashBank A,Tbl_Account B Where A.AccCode=B.AccCode", "Cash", "Account", "A.AccCode", this, "where", "Account Type", "Account Code", "Asc", "B.AccName", "Account Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("select distinct Acccode, Accname from viwcash", "Account", "Acccode", "Accname", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "CurrencyMaster":
                    SW.SWComSearch("select distinct CurrencyCode, CurrencyName from Tbl_CurrencyMaster", "CurrencyMaster", "CurrencyCode", "CurrencyName", this, "", "Currency Code", "Currency Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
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
                            GrdCash.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdCash.CurrentCell = GrdCash.Rows[RowCount - 1].Cells[3];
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
                            GrdCash.CurrentRow.Cells[3].Selected = true;
                            GrdCash.CurrentCell = GrdCash.CurrentRow.Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "Cash":
                    TxtSAccountType.Text = FrmView.listvar;
                    con = SW.SwotConnection();
                    con.Open();

                    DataTable dt3 = new DataTable();
                    dt3 = BL.SelectCashMaster("",FrmView.ListSubVar,"Show",FrmView.ListSubVar1);
                    if (dt3.Rows.Count>0)
                    {
                       for(int i=0;i<dt3.Rows.Count;i++)
                        {
                            TxtSAccountType.Text = FrmView.listvar;
                            GrdSCashBank.CurrentRow.Cells[1].Value = dt3.Rows[i]["AccCode"].ToString();
                        }
                    }

                    break;
                case "CurrencyMaster":
                        GrdCash.CurrentRow.Cells[2].Value = FrmView.listvar;
                        GrdCash.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                        GrdCash.CurrentRow.Cells[4].Selected = true;
                        GrdCash.CurrentCell = GrdCash.CurrentRow.Cells[4];
                    break;
            }
        }

        private void FillGrid()
        {
            GrdSCashBank.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dt1=new DataTable();
            dt1= BL.SelectCashMaster("","","FillGrid","");
            if (dt1.Rows.Count>0)
            {
               for(int i=0;i<dt1.Rows.Count;i++)
                {
                    GrdSCashBank.Rows.Add();
                    GrdSCashBank.Rows[i].Cells[0].Value = dt1.Rows[i]["Account"].ToString();
                    GrdSCashBank.Rows[i].Cells[1].Value = dt1.Rows[i]["AccCode"].ToString();
                }
            }
        }

        public void DisplayDtTable(String Type)
        {
            GrdCash.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            string SGroupHead = Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value);
            string SAcCode = Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value);
            DataTable dt2 = new DataTable();
            dt2 = BL.SelectCashMaster(SGroupHead, SAcCode, "SelectDt","");
            if (dt2.Rows.Count>0)
            {
                for(int i=0; i<dt2.Rows.Count;i++)
                {
                    GrdCash.Rows.Add();
                    GrdCash.Rows[i].Cells[0].Value = dt2.Rows[i]["AccCode"].ToString();
                    GrdCash.Rows[i].Cells[1].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt2.Rows[i]["AccCode"].ToString());
                    GrdCash.Rows[i].Cells[2].Value = dt2.Rows[i]["CurrencyCode"].ToString();
                    GrdCash.Rows[i].Cells[3].Value = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", dt2.Rows[i]["CurrencyCode"].ToString());
                    GrdCash.Rows[i].Cells[4].Value = dt2.Rows[i]["AccountNo"].ToString();
                    GrdCash.Rows[i].Cells[5].Value = dt2.Rows[i]["BranchName"].ToString();
                    GrdCash.Rows[i].Cells[6].Value = dt2.Rows[i]["IFSCCode"].ToString();
                    GrdCash.Rows[i].Cells[7].Value = dt2.Rows[i]["BankAddress"].ToString();
                    GrdCash.Rows[i].Cells[8].Value = dt2.Rows[i]["ContactName"].ToString();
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
                        Callsearch("Cash");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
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
                Callsearch("Cash");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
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
                    Callsearch("Cash");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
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
                StrAction = "Save";
                FillGrid();
                SW.SetFunctionalrights("Accounts", "Cash Bank");
                SW.SWFormButtonStatus(this, "Save");
                CmbAccountType.Focus();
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
                        SW.SetFunctionalrights("Accounts", "Cash Bank");
                        //FrmCashBank_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Receipt = Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value);
                       String AcCode = Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value);
                       CmbAccountType.Text = Receipt;
                        DisplayDtTable("SelectDt");
                        TpCash.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCashBank.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Cash Bank");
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
                            DeleteDtData = BL.SelectCashMaster(Convert.ToString(GrdSCashBank.CurrentRow.Cells[0].Value), Convert.ToString(GrdSCashBank.CurrentRow.Cells[1].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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

        private void GrdSCashBank_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCashBank);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                        FrmV.Show(this);
                    }
                    else if (GrdCash.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("CurrencyMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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
                    GrdCash.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[4].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[5].ReadOnly = true;
                    GrdCash.CurrentRow.Cells[6].ReadOnly = true;
                }
                else
                {
                    GrdCash.CurrentRow.Cells[2].ReadOnly = false ;
                    GrdCash.CurrentRow.Cells[3].ReadOnly = false ;
                    GrdCash.CurrentRow.Cells[4].ReadOnly = false ;
                    GrdCash.CurrentRow.Cells[5].ReadOnly = false ;
                    GrdCash.CurrentRow.Cells[6].ReadOnly = false ;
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

        private void GrdCash_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                    FrmV.ShowDialog(this);
                }
                else if (GrdCash.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("CurrencyMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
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

        private void GrdSCashBank_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCashBank);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpCash_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpCash.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Cash Bank");
                    SW.SWCntrlsClear(this);
                    GrdCash.Rows.Clear();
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
                    con.Open();
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectCashMaster(TxtSAccountType.Text,FrmView.ListSubVar, "TextChanged","");
                    GrdSCashBank.Rows.Clear();
                    if (dt1.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {
                            GrdSCashBank.Rows.Add();
                            GrdSCashBank.Rows[i].Cells[0].Value = dt1.Rows[i]["Account"].ToString();
                            GrdSCashBank.Rows[i].Cells[1].Value = dt1.Rows[i]["AccCode"].ToString();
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
                SW.SetFunctionalrights("Accounts", "Cash Bank");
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

        private void GrdCash_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdCash.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                    FrmV.Show(this);
                }
                else if (GrdCash.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("CurrencyMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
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
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Bank Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cash Bank Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpCash, e);
            base.OnKeyDown(e);

        }
    }
}
