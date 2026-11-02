using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class AccountCategory : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con = new SqlConnection();
        public AccountCategory()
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
        private void AccountCategory_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdAccCategory);
                SW.SWRowHeaderNo(GrdAccCategory);
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.Category("", "", "AccountAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtMainCategoryName, DtSelect);
                //*****//
                SW.SetFunctionalrights("Accounts", "Account Category");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();

               
                
                      string Acccodef = SW.SWGet_Name("AccountCodeFormat", "Tbl_SettingsScreen", "1", "1");


                      if (Acccodef == "Group Wise")
                      {
                          label3.Visible = true;
                          TxtEntryNo.Visible = true;


                          //listCategory.Items.Add("Capital Account-1");
                          //listCategory.Items.Add("Loans (Liability)-2");
                          //listCategory.Items.Add("Current Liabilities-3");
                          //listCategory.Items.Add("Fixed Assets-4");
                          //listCategory.Items.Add("Investments-5");
                          //listCategory.Items.Add("Current Assets-6");
                          //listCategory.Items.Add("Branch/Divisions-7");
                          //listCategory.Items.Add("Misc.Expenses(ASSET)-8");
                          //listCategory.Items.Add("Suspense A/C-9");
                          //listCategory.Items.Add("Sales Accounts-10");
                          //listCategory.Items.Add("Purchase Accounts-11");
                          //listCategory.Items.Add("Direct Incomes-12");
                          //listCategory.Items.Add("Indirect Incomes-13");
                          //listCategory.Items.Add("Direct Expenses-14");
                          //listCategory.Items.Add("Indirect Expenses-15");
                          //listCategory.Items.Add("Fixed Liabilities-16");
                          //txtFallsUnder.Focus();

                      }
                      else
                      {
                          label3.Visible = false;
                          TxtEntryNo.Visible = false;

                          //
                      

                      }
                      listCategory.Items.Add("Capital Account");
                      listCategory.Items.Add("Loans (Liability)");
                      listCategory.Items.Add("Current Liabilities");
                      listCategory.Items.Add("Fixed Assets");
                      listCategory.Items.Add("Investments");
                      listCategory.Items.Add("Current Assets");
                      listCategory.Items.Add("Branch/Divisions");
                      listCategory.Items.Add("Misc.Expenses(ASSET)");
                      listCategory.Items.Add("Suspense A/C");
                      listCategory.Items.Add("Sales Accounts");
                      listCategory.Items.Add("Purchase Accounts");
                      listCategory.Items.Add("Direct Incomes");
                      listCategory.Items.Add("Indirect Incomes");
                      listCategory.Items.Add("Direct Expenses");
                      listCategory.Items.Add("Indirect Expenses");
                      listCategory.Items.Add("Fixed Liabilities");
                      txtFallsUnder.Focus();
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
                if (txtFallsUnderName.Text == "")
                {
                    MessageBox.Show("Falls Under should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtFallsUnderName.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertIntoTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertIntoTable(StrFlagtype);
            }
            else if (StrAction == "Delete")
            {
                StrFlagtype = "Delete";
                InsertIntoTable(StrFlagtype);
            }
        }
        private void InsertIntoTable(String Type)
        {
            dt.Rows.Clear();

            dt = BL.AccountCategory(txtFallsUnderName.Text, txtMainCategoryName.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, txtGroup1.Text, TxtEntryNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Account Category");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtFallsUnderName.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.Category("", "", "AccountAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtMainCategoryName, DtSelect);
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TbCtrlAccountCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAccountCategory.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    txtFallsUnderName.Clear();
                    txtMainCategoryName.Clear();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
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
        private void FillGrid()
        {
            SqlConnection con = SW.SwotConnection();
            GrdAccCategory.Rows.Clear();
            DataTable DT = new DataTable();
            DT = BL.Category("", "", "FillGrid");            
            if (DT.Rows.Count>0)
            {
                for (int i = 0; i < DT.Rows.Count;i++)
                {
                    GrdAccCategory.Rows.Add();
                    GrdAccCategory.Rows[i].Cells[0].Value = DT.Rows[i]["FallsUnder"].ToString();
                    GrdAccCategory.Rows[i].Cells[1].Value = DT.Rows[i]["MainCategory"].ToString();
                    GrdAccCategory.Rows[i].Cells[2].Value = Convert.ToString(DT.Rows[i]["Code"]);
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Falls":
                    SW.SWComSearch("select distinct FallsUnder,MainCategory from tbl_AccountCategory", "Falls", "FallsUnder", "MainCategory", this, "", "Falls Under", "Main Category", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Falls":
                    txtFallsUnder.Text = FrmView.listvar;
                    break;
            }
        }
        private void listCategory_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void listCategory_DoubleClick(object sender, EventArgs e)
        {
            txtFallsUnderName.Text = listCategory.SelectedItem.ToString();
        }

        private void AccountCategory_KeyPress(object sender, KeyPressEventArgs e)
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

        private void AccountCategory_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Account Category");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Account Category");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    txtFallsUnderName.Focus();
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

        private void GrdAccCategory_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdAccCategory.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Account Category");
                        //AccountCategory_Activated("", e);
                        StrAction = "Update";
                        txtFallsUnderName.Text = Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value);
                        txtMainCategoryName.Text = Convert.ToString(GrdAccCategory.CurrentRow.Cells[1].Value);
                        TxtEntryNo.Text = Convert.ToString(GrdAccCategory.CurrentRow.Cells[2].Value);
                        txtGroup1.Text = SW.SWGet_Name("Group1", "tbl_AccountCategory", "FallsUnder", txtFallsUnderName.Text);
                        TbCtrlAccountCategory.SelectedTab = Add;
                        txtFallsUnderName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdAccCategory.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "Account Category");
                        //AccountCategory_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            con = SW.SwotConnection();
                            con.Open();
                            dt = BL.Category( Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value),"","Delete");
                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            FillGrid();
                            //***Auto Complete
                            DataTable DtSelect = new DataTable();
                            DtSelect = BL.Category("", "", "AccountAutoComplete");
                            SW.SWSetAutoCompleteTextBox(txtMainCategoryName, DtSelect);
                            //*****//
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

        private void GrdAccCategory_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAccCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccCategory_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAccCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFallsUnder_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Falls");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountCategory");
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

        private void txtFallsUnder_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Falls");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountCategory");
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

        private void txtFallsUnder_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtFallsUnder.Text != "")
                {                    
                    SqlConnection con = SW.SwotConnection();
                    DataTable dt = new DataTable();
                    dt = BL.Category(txtFallsUnder.Text,"", "TextChanged");
                    GrdAccCategory.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdAccCategory.Rows.Add();
                            GrdAccCategory.Rows[i].Cells[0].Value = dt.Rows[i]["FallsUnder"].ToString();
                            GrdAccCategory.Rows[i].Cells[1].Value = dt.Rows[i]["MainCategory"].ToString();
                            GrdAccCategory.Rows[i].Cells[2].Value = Convert.ToString(dt.Rows[i]["Code"]);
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

        private void txtFallsUnder_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtFallsUnder, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFallsUnder_Leave(object sender, EventArgs e)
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

        private void txtFallsUnder_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Falls");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountCategory");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
                txtFallsUnder.Clear();
                txtFallsUnder.Focus();              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AccountCategory_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Account Category", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Account Category", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void txtMainCategoryName_TextChanged(object sender, EventArgs e)
        {

             
           
        }

        private void txtMainCategoryName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtMainCategoryName_KeyDown(object sender, KeyEventArgs e)
        {
             
        }

        private void txtMainCategoryName_Leave(object sender, EventArgs e)
        {
            
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlAccountCategory, e);
            base.OnKeyDown(e);

        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
        
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtEntryNo.Text), e);
        }
    }
}
