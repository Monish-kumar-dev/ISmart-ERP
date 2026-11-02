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
    public partial class FrmServiceTaxAbatement : Form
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
        int IncNo;
        public FrmServiceTaxAbatement()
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
                        CodeGen();
                    }
                    GrdService.Rows.Clear();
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

        private void InsertTable(string FlagType)
        {
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtTransNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Service1", typeof(string)));
            DtData.Columns.Add(new DataColumn("SerDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("Abatement", typeof(string)));
            DtData.Columns.Add(new DataColumn("AttServiceTax", typeof(string)));
            DtData.Columns.Add(new DataColumn("Provider", typeof(string)));
            DtData.Columns.Add(new DataColumn("Receipent", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdService.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["TransactionNo"] = Convert.ToString(com);
                DRow["Service1"] = Convert.ToString(GrdService.Rows[i].Cells[0].Value);
                DRow["SerDescription"] = Convert.ToString(GrdService.Rows[i].Cells[1].Value);
                DRow["Abatement"] = Convert.ToString(GrdService.Rows[i].Cells[2].Value);
                DRow["AttServiceTax"] = Convert.ToString(GrdService.Rows[i].Cells[3].Value);
                DRow["Provider"] = Convert.ToString(GrdService.Rows[i].Cells[4].Value);
                DRow["Receipent"] = Convert.ToString(GrdService.Rows[i].Cells[5].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            int IncNo1;
            IncNo1 = Convert.ToInt32(com.ToString().Substring(2, 3));

            dt = BL.SerTaxabatement(com.ToString(), TxtTDate.Text, IncNo1, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"), DtAllocate, FlagType);


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtTransNo.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_SerTaxAbatementHt", "IncNo", "", "","", "");
            TxtTransNo.Text = "ST" + Convert.ToString(String.Format("{0:D3}", IncNo));
            TxtTDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        }

        private void FrmServiceTaxAbatement_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWFormColor(this);
                SW.SWGridColor(GrdService);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdService);
                SW.SWRowHeaderNo(GrdType);
                SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                StrAction = "Save";
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");
                TxtTransNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String Type)
        {
            GrdService.Rows.Clear();
            string SCategoryName = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
            DataTable dtdisp = new DataTable();
            dtdisp = BL.SelectSerTaxabatement(SCategoryName, "SelectDt");
            if (dtdisp.Rows.Count > 0)
            {
                GrdService.Rows.Clear();
                for (int i = 0; i < dtdisp.Rows.Count; i++)
                {
                    GrdService.Rows.Add();
                    GrdService.Rows[i].Cells[0].Value = dtdisp.Rows[i]["Service1"].ToString();
                    GrdService.Rows[i].Cells[1].Value = dtdisp.Rows[i]["SerDescription"].ToString();
                    GrdService.Rows[i].Cells[2].Value = dtdisp.Rows[i]["Abatement"].ToString();
                    GrdService.Rows[i].Cells[3].Value = dtdisp.Rows[i]["AttServiceTax"].ToString();
                    GrdService.Rows[i].Cells[4].Value = dtdisp.Rows[i]["Provider"].ToString();
                    GrdService.Rows[i].Cells[5].Value = dtdisp.Rows[i]["Receipent"].ToString();
                }
            }

        }
        private void FillGrid()
        {
            GrdType.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.SelectSerTaxabatement("", "FillGrid");
            if (dtf.Rows.Count > 0)
            {
                for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdType.Rows.Add();

                    GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["TransactionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = (Convert.ToDateTime(dtf.Rows[i]["TransactionDate"])).ToString("dd/MM/yyyy");
                }
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                        //FrmServiceTaxAbatement_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtTransNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        TxtTDate.Text = (Convert.ToDateTime(GrdType.CurrentRow.Cells[1].Value)).ToString("dd/MM/yyyy");
                        DisplayDtTable("SelectDt");
                        tbCntrlStax.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                        //FrmServiceTaxAbatement_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectSerTaxabatement(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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

        private void FrmServiceTaxAbatement_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Abatement", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Service Tax Abatement", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmServiceTaxAbatement_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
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
                StrAction = "Cancel";
                SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdService.Rows.Clear();
                    CodeGen();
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
                TxtSTranNo.Clear();
                GrdType.Rows.Clear();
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
            try
            {
                switch (_strOpt)
                {
                    case "Service":
                        SW.SWComSearch("Select TransactionNo,TransactionDate from Tbl_SerTaxAbatementHt", "Service", "TransactionNo", "TransactionDate", this, "", "Transaction No", "Transaction Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Service":
                    TxtSTranNo.Text = FrmView.listvar;
                    break;
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Accounts", "Service Tax Abatement");
                    GrdType.Rows.Clear();
                    FillGrid();
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdService.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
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

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            GrdType.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.SelectSerTaxabatement(TxtSTranNo.Text, "TextChanged");
            GrdType.Rows.Clear();
            if (dtf.Rows.Count > 0)
            {
                for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdType.Rows.Add();

                    GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["TransactionNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = (Convert.ToDateTime(dtf.Rows[i]["TransactionDate"])).ToString("MM/dd/yyyy");
                }
            }
        }

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Service");
                FrmView Frmv = new FrmView(this, "SerTaxAbtement");
                Frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Service");
                        FrmView Frmv = new FrmView(this, "SerTaxAbtement");
                        Frmv.ShowDialog();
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

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                    GrdService.Rows.Clear();
                        CodeGen();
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

        private void GrdService_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdService);
        }

        private void GrdService_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdService);
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Service");
                FrmView Frmv = new FrmView(this, "SerTaxAbtement");
                Frmv.ShowDialog();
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                //CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }

        private void TxtTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }

        private void GrdService_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdService, 1, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdService);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdService.Rows.Insert(GrdService.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdService);
        }

        private void GrdService_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            LblRowInsert.Visible = true;
            if (GrdService.RowCount > 1)
            {
                lblrow.Visible = true;
            }
            else
            {
                lblrow.Visible = false;
            }
        }

        private void GrdService_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            LblRowInsert.Visible = false;
        }

        private void TxtSTranNo_Enter(object sender, EventArgs e)
        {
            LblEditF1.Visible = true;
        }

        private void TxtSTranNo_Leave(object sender, EventArgs e)
        {
            LblEditF1.Visible = false;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(tbCntrlStax, e);
            base.OnKeyDown(e);

        }

        private void TxtTDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTDate);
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
    
    }
}
