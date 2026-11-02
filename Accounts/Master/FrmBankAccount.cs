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
    public partial class FrmBankAccount : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        SqlConnection con;

        public FrmBankAccount()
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
        private void AutoBankCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                DataTable dt3 = new DataTable();
                dt3 = BL.SelectBankMaster("", "Max");
                if (dt3.Rows.Count > 0)
                {
                    TmpStr = dt3.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String OperationCode = "BK" + TmpInc;
                        TxtBankCode.Text = OperationCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String OperationCode = "BK" + TmpInc.ToString();
                        TxtBankCode.Text = OperationCode.ToString();
                    }
                }
                SW.SwotConnection().Close();
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SBankMaster":
                    SW.SWComSearch("select BankCode,BankName from Tbl_BankAccount", "SBankMaster", "BankCode", "BankName", this, "", "Bank Code", "Bank Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SBankMaster":
                    TxtSBankCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertBankMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertBankMaster(StrFlagtype);
            }
        }

        private void InsertBankMaster(String Type)
        {
            dt.Rows.Clear();

            dt = BL.InsertBankMaster(TxtBankCode.Text, txtBankName.Text, TxtAccountNo.Text, TxtAccountName.Text, txtAddress.Text,
                TxtMICRCode.Text, TxtIFSCode.Text, Convert.ToInt32(TmpInc), SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Bank Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtBankCode.Focus();
                AutoBankCode();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectBankMaster("", "BankAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtBankName, DtSelect);
                DtSelect =BL.SelectBankMaster("", "AccNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtAccountNo, DtSelect);
                DtSelect =BL.SelectBankMaster("", "AccNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtAccountName, DtSelect);
                DtSelect =BL.SelectBankMaster("", "AddressAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtAddress, DtSelect);
                DtSelect =BL.SelectBankMaster("", "MICRCentreAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtMICRCode, DtSelect);
                DtSelect =BL.SelectBankMaster("", "IFSAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIFSCode, DtSelect);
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
                if (TxtBankCode.Text == "")
                {
                    MessageBox.Show("Bank Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtBankCode.Focus();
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
                    SW.SetFunctionalrights("Accounts", "Bank Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoBankCode();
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


        private void FillGrid()
        {
            //GrdBankAccount.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectBankMaster("", "FillGrid");
            if (dt1.Rows.Count > 0)
            {

                GrdBankAccount.AutoGenerateColumns = false;
                GrdBankAccount.DataSource = dt1;
                SW.SWRowHeaderNo(GrdBankAccount);
            }
            else
            {
                GrdBankAccount.AutoGenerateColumns = false;
                GrdBankAccount.DataSource = dt1;
                GrdBankAccount.Refresh();
            }
                //for (int i = 0; i < dt1.Rows.Count; i++)
                //{
                //    GrdBankAccount.Rows.Add();
                //    GrdBankAccount.Rows[i].Cells[0].Value = dt1.Rows[i]["BankCode"].ToString();
                //    GrdBankAccount.Rows[i].Cells[1].Value = dt1.Rows[i]["BankName"].ToString();
                //    GrdBankAccount.Rows[i].Cells[2].Value = dt1.Rows[i]["AccountNo"].ToString();
                //    GrdBankAccount.Rows[i].Cells[3].Value = dt1.Rows[i]["AccountName"].ToString();
                //}
            
        }

        private void FillGrid1()
        {
            con = SW.SwotConnection();
            con.Open();
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectBankMaster("", "ShowAll");
            if (dt1.Rows.Count > 0)
            {
                GrdBankAccount.AutoGenerateColumns = false;
                GrdBankAccount.DataSource = dt1;
                SW.SWRowHeaderNo(GrdBankAccount);
            }
            else
            {
                GrdBankAccount.AutoGenerateColumns = false;
                GrdBankAccount.DataSource = dt1;
                GrdBankAccount.Refresh();
            }
        }

        private void FrmBankAccount_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                SW.SetFunctionalrights("Accounts", "Bank Master");
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBankAccount_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBankAccount_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdBankAccount);
                SW.SWRowHeaderNo(GrdBankAccount);
                SW.SetFunctionalrights("Accounts", "Bank Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoBankCode();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectBankMaster("", "BankAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtBankName, DtSelect);
                DtSelect = BL.SelectBankMaster("", "AccNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtAccountNo, DtSelect);
                DtSelect = BL.SelectBankMaster("", "AccNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtAccountName, DtSelect);
                DtSelect = BL.SelectBankMaster("", "AddressAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtAddress, DtSelect);
                DtSelect = BL.SelectBankMaster("", "MICRCentreAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtMICRCode, DtSelect);
                DtSelect =BL.SelectBankMaster("", "IFSAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIFSCode, DtSelect);
                TxtBankCode.Focus();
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

        private void TxtSBankCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SBankMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankMaster");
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

        private void TxtSBankCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSBankCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBankCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SBankMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankMaster");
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

        private void TxtSBankCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SBankMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BankMaster");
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

        private void TxtSBankCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBankCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                DataTable dt2 = new DataTable();
                dt2 = BL.SelectBankMaster(TxtSBankCode.Text, "TextChanged");
                //GrdBankAccount.Rows.Clear();
                if (dt2.Rows.Count > 0)
                {

                    GrdBankAccount.AutoGenerateColumns = false;
                    GrdBankAccount.DataSource = dt2;
                    SW.SWRowHeaderNo(GrdBankAccount);

                    //for (int i = 0; i < dt2.Rows.Count; i++)
                    //{
                    //    GrdBankAccount.Rows.Add();
                    //    GrdBankAccount.Rows[i].Cells[0].Value = dt2.Rows[i]["BankCode"].ToString();
                    //    GrdBankAccount.Rows[i].Cells[1].Value = dt2.Rows[i]["BankName"].ToString();
                    //    GrdBankAccount.Rows[i].Cells[2].Value = dt2.Rows[i]["AccountNo"].ToString();
                    //    GrdBankAccount.Rows[i].Cells[3].Value = dt2.Rows[i]["AccountName"].ToString();
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                con.Close();
            }
        }

        private void GrdBankAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdBankAccount.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdBankAccount.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Master");
                        //FrmBankAccount_Activated("", e);
                        StrAction = "Update";

                        TxtBankCode.Text = Convert.ToString(GrdBankAccount.CurrentRow.Cells[0].Value);
                        DataTable SelectDtData = new DataTable();
                        SelectDtData = BL.SelectBankMaster(Convert.ToString(GrdBankAccount.CurrentRow.Cells[0].Value), "SelectDt");
                        if (SelectDtData.Rows.Count > 0)
                        {
                            for (int i = 0; i < SelectDtData.Rows.Count; i++)
                            {
                                txtBankName.Text = SelectDtData.Rows[i]["BankName"].ToString();
                                TxtAccountNo.Text = SelectDtData.Rows[i]["AccountNo"].ToString();
                                TxtAccountName.Text = SelectDtData.Rows[i]["AccountName"].ToString();
                                txtAddress.Text = SelectDtData.Rows[i]["Address"].ToString();
                                TxtMICRCode.Text = SelectDtData.Rows[i]["MICRCode"].ToString();
                                TxtIFSCode.Text = SelectDtData.Rows[i]["IFSCode"].ToString();
                                SW.SWFormButtonStatus(this, "Update");
                            }
                        }

                    }
                    else if (GrdBankAccount.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Bank Master");
                        //FrmBankAccount_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectBankMaster(Convert.ToString(GrdBankAccount.CurrentRow.Cells[0].Value), "Delete");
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
                                DtSelect = BL.SelectBankMaster("", "BankAutoComplete");
                                SW.SWSetAutoCompleteTextBox(txtBankName, DtSelect);
                                DtSelect =BL.SelectBankMaster("", "AccNoAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtAccountNo, DtSelect);
                                DtSelect =BL.SelectBankMaster("", "AccNameAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtAccountName, DtSelect);
                                DtSelect =BL.SelectBankMaster("", "AddressAutoComplete");
                                SW.SWSetAutoCompleteTextBox(txtAddress, DtSelect);
                                DtSelect =BL.SelectBankMaster("", "MICRCentreAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtMICRCode, DtSelect);
                                DtSelect =BL.SelectBankMaster("", "IFSAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtIFSCode, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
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
            finally
            {
                con.Close();
            }
        }

        private void GrdBankAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankAccount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBankAccount_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBankAccount);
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
                TxtSBankCode.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                con.Close();
                TxtSBankCode.Focus();
            }
        }

        private void FrmBankAccount_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Bank Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void LblMICRCode_Click(object sender, EventArgs e)
        {



        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void LblBank_Click(object sender, EventArgs e)
        {

        }

        private void LblAccountNo_Click(object sender, EventArgs e)
        {

        }
    }
}
