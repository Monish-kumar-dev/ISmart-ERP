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
    public partial class FrmLoanSplitUp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();




        public FrmLoanSplitUp()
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

        private void FrmLoanSplitUp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLoanSplitUp);
                SW.SWRowHeaderNo(GrdLoanSplitUp);
                SW.SWGridColor(GrdSLoanSplitUp);
                SW.SWRowHeaderNo(GrdSLoanSplitUp);
                SW.SetFunctionalrights("HR", "Loan Splitup");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEffectiveDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FillGrid();
                TxtEmployeeCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLoanSplitUp_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLoanSplitUp_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Loan Splitup");
                e.Cancel = true;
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                    SW.SWComSearch("Select Distinct A.EmployeeCode,B.EmployeeName From ViwLoanSplitUp A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.LoanRequestNo Not In (Select LoanRequestNo From Tbl_LoanSplitUp) ", "Employee", "A.EmployeeCode", "B.Employeename", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SEmployee":
                    SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName from Tbl_LoanSplitUp a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and SUBSTRING(A.LoanRequestNo,9,9)='" + MdlAuto.StrAccYear + "'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Desc", "", "Month", "", "Year", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    GrdLoanSplitUp.Rows.Clear();

                    dt = BL.SelectLoanSplitUp(TxtEmployeeCode.Text, "", "ShowRecords");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLoanSplitUp.Rows.Add();
                            GrdLoanSplitUp.Rows[i].Cells[0].Value = dt.Rows[i]["LoanRequestNo"].ToString();
                            GrdLoanSplitUp.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LoanRequestDate"]).ToString("dd/MM/yyyy");
                            GrdLoanSplitUp.Rows[i].Cells[2].Value = dt.Rows[i]["Subject"].ToString();
                            GrdLoanSplitUp.Rows[i].Cells[3].Value = dt.Rows[i]["LoanAmount"].ToString();
                            Double PMonth = Convert.ToDouble(SW.SWGet_Name("LoanPeriodMonth", "ViwLoanSplitUp", "LoanRequestNo", dt.Rows[i]["LoanRequestNo"].ToString()));
                            Double PYear = Convert.ToDouble(SW.SWGet_Name("LoanPeriodYear", "ViwLoanSplitUp", "LoanRequestNo", dt.Rows[i]["LoanRequestNo"].ToString()));
                            Double LoanMonths = PMonth + (PYear * 12);
                            GrdLoanSplitUp.Rows[i].Cells[4].Value = (Convert.ToDouble(dt.Rows[i]["LoanAmount"].ToString()) / LoanMonths).ToString();
                        }
                    }
                    Calculate();
                    BtnSubmit.Focus();
                    break;

                case "SEmployee":
                    TxtSEmployeeCode.Text = FrmView.listvar;
                    GrdSLoanSplitUp.Focus();
                    break;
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

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("LoanRequestNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("LoanRequestDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("LoanDescription", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalOrWorkedDays", typeof(String)));
            DtData.Columns.Add(new DataColumn("EMI", typeof(String)));
            DtData.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));


            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdLoanSplitUp.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EmployeeCode"] = Convert.ToString(TxtEmployeeCode.Text);
                DRow["LoanRequestNo"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[0].Value);
                DRow["LoanRequestDate"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[1].Value);
                DRow["LoanDescription"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[2].Value);
                DRow["Amount"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[3].Value);
                DRow["EMI"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[4].Value);
                DRow["VoucherNo"] = Convert.ToString(GrdLoanSplitUp.Rows[i].Cells[5].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt = BL.LoanSplitUp(TxtEmployeeCode.Text, Type, DtAllocate, TxtEffectiveDate.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdLoanSplitUp.Rows.Clear();
                SW.SetFunctionalrights("HR", "Loan Splitup");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEmployeeCode.Focus();
                FillGrid();
                TxtEffectiveDate.Enabled = true;
                DTP5.Enabled = true;
                TxtEffectiveDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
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
                if (TxtEmployeeCode.Text == "")
                {
                    MessageBox.Show("Employee Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEmployeeCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdLoanSplitUp))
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
                    SW.SetFunctionalrights("HR", "Loan Splitup");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdLoanSplitUp.Rows.Clear();
                    StrAction = "Save";
                    TxtEmployeeCode.Focus();
                    TxtEffectiveDate.Enabled = true;
                    DTP5.Enabled = true;
                    TxtEffectiveDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    LblHelp.Visible = true;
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

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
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

        private void GrdLoanSplitUp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdLoanSplitUp.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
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

        private void GrdLoanSplitUp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLoanSplitUp_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdLoanSplitUp, 0, 13);
            //    }
            //    if (e.KeyCode == Keys.F2)
            //    {
            //        SW.STRowDelete(GrdLoanSplitUp);
            //    }
            //    SW.SWRowHeaderNo(GrdLoanSplitUp);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdLoanSplitUp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLoanSplitUp);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Calculate()
        {
            Double EMI = 0.00, Amount = 0.00;
            for (int i = 0; i < GrdLoanSplitUp.RowCount - 1; i++)
            {
                EMI = EMI + Convert.ToDouble(GrdLoanSplitUp.Rows[i].Cells[4].Value);
                Amount = Amount + Convert.ToDouble(GrdLoanSplitUp.Rows[i].Cells[3].Value);
            }
            TxtEMI.Text = EMI.ToString();
            TxtTotal.Text = Amount.ToString();
        }

        private void TxtSEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEmployee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtSEmployeeName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SEmployee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtSEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEmployee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanSplitUp");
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

        private void TxtSEmployeeName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEmployeeCode.Text != "")
                {
                    //GrdSLoanSplitUp.Rows.Clear();
                    FlxSLoanSplitUp.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectLoanSplitUp(TxtSEmployeeCode.Text, "", "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxSLoanSplitUp.Rows.Add();
                            FlxSLoanSplitUp[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                            FlxSLoanSplitUp[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                            FlxSLoanSplitUp[i + 1, 3] = dt.Rows[i]["LoanRequestNo"].ToString();
                            FlxSLoanSplitUp[i + 1, 4] = dt.Rows[i]["Amount"].ToString();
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

        private void GrdSLoanSplitUp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSLoanSplitUp.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSLoanSplitUp.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmLoanSplitUp_Activated("", e);
                        SW.SetFunctionalrights("HR", "Loan Splitup");
                        StrAction = "Update";
                        TxtEmployeeCode.Text = Convert.ToString(GrdSLoanSplitUp.CurrentRow.Cells[0].Value);
                        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);

                        DisplayDtTable(TxtEmployeeCode.Text, Convert.ToString(GrdSLoanSplitUp.CurrentRow.Cells[2].Value), "Select");
                        TpLoanSplitUp.SelectedTab = Add;
                        BtnSubmit.Focus();
                        TxtEffectiveDate.Enabled = false;
                        DTP5.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSLoanSplitUp.CurrentCell.ColumnIndex == 5)
                    {
                        // FrmLoanSplitUp_Activated("", e);
                        SW.SetFunctionalrights("HR", "Loan Splitup");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLoanSplitUp(Convert.ToString(GrdSLoanSplitUp.CurrentRow.Cells[0].Value), Convert.ToString(GrdSLoanSplitUp.CurrentRow.Cells[2].Value), "Delete");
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
                            TxtEffectiveDate.Enabled = true;
                            DTP5.Enabled = true;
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

        private void GrdSLoanSplitUp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLoanSplitUp);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLoanSplitUp_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLoanSplitUp);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String ElementCode, String LoanRequestNo, String Type)
        {
            GrdLoanSplitUp.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLoanSplitUp(ElementCode, LoanRequestNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdLoanSplitUp.Rows.Add();
                    GrdLoanSplitUp.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["LoanRequestNo"].ToString();
                    GrdLoanSplitUp.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyy");
                    GrdLoanSplitUp.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["LoanDescription"].ToString();
                    GrdLoanSplitUp.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                    GrdLoanSplitUp.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["EMI"].ToString();
                    GrdLoanSplitUp.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["VoucherNo"].ToString();

                }
            }
            //TxtEffectiveDate.Text =Convert.ToDateTime(SelectDtData.Rows[0]["EffectiveDate"].ToString()).ToString("dd/MM/yyyy");
            Calculate();
        }

        private void FillGrid()
        {
            //GrdSLoanSplitUp.Rows.Clear();
            FlxSLoanSplitUp.Rows.Count = 1;
             DataTable dt = new DataTable();
            dt = BL.SelectLoanSplitUp(MdlAuto.StrAccYear, "", "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxSLoanSplitUp.Rows.Add();
                    FlxSLoanSplitUp[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                    FlxSLoanSplitUp[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                    FlxSLoanSplitUp[i + 1, 3] = dt.Rows[i]["LoanRequestNo"].ToString();
                    FlxSLoanSplitUp[i + 1, 4] = dt.Rows[i]["Amount"].ToString();
                }
                SW.SWRowHeaderNoComp(FlxSLoanSplitUp);
            }
            FlxSLoanSplitUp.ClearFilter(1);
            FlxSLoanSplitUp.ClearFilter(2);
            FlxSLoanSplitUp.ClearFilter(3);
            FlxSLoanSplitUp.ClearFilter(4);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEmployeeCode.Clear();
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

        private void TpLoanSplitUp_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpLoanSplitUp.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    GrdLoanSplitUp.Rows.Clear();
                    //FlxSLoanSplitUp.Rows.Count = 1;
                    TxtEffectiveDate.Enabled = true;
                    DTP5.Enabled = true;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtEffectiveDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void GrdLoanSplitUp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLoanSplitUp.CurrentRow.Cells[0].Value) != "" || GrdLoanSplitUp.CurrentRow.Cells[0].Value != null)
                {
                    //if (GrdLoanSplitUp.CurrentCell.ColumnIndex == 6)
                    //{
                    //    MdlAuto.StrLoanEmployeeCode =SW.SWGet_Name("EmployeeName","Tbl_EmployeeMaster","EmployeeCode", TxtEmployeeCode.Text);
                    //    MdlAuto.StrLoanNoVoucher = Convert.ToString(GrdLoanSplitUp.CurrentRow.Cells[0].Value);
                    //    MdlAuto.StrLoanEmployeeAmount = Convert.ToString(GrdLoanSplitUp.CurrentRow.Cells[3].Value);
                    //    GrpPayment.Visible = true;
                    //    GrpPayment.BringToFront();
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
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                //GrpPayment.Visible = false;
                //GrpPayment.SendToBack();
                //if (RdBtnBankPay.Checked == true)
                //{
                //    FrmBankPaymentsLoan BankPaymentLoan = new FrmBankPaymentsLoan();
                //    BankPaymentLoan.Show();
                //    BankPaymentLoan.WindowState = FormWindowState.Normal;
                //    BankPaymentLoan.BringToFront();
                //}
                //else if (RdBtnCashPay.Checked == true)
                //{
                //    FrmCashPaymentsLoan CashPaymentsLoan = new FrmCashPaymentsLoan();
                //    CashPaymentsLoan.Show();
                //    CashPaymentsLoan.WindowState = FormWindowState.Normal;
                //    CashPaymentsLoan.BringToFront();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel2_Click(object sender, EventArgs e)
        {
            try
            {
                GrpPayment.Visible = false;
                GrpPayment.SendToBack();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLoanSplitUp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan SplitUp", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan SplitUp", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEffectiveDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtEffectiveDate);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffectiveDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffectiveDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffectiveDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxSLoanSplitUp_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int CurrentRow = FlxSLoanSplitUp.Row;
                int CurrentRow1 = FlxSLoanSplitUp.MouseRow;
                if (CurrentRow >= 1 && CurrentRow1 > 0)
                {
                if (Convert.ToString(FlxSLoanSplitUp[CurrentRow, 1]) != "")
                {
                    if (FlxSLoanSplitUp.ColSel == 5)
                    {
                        //FrmLoanSplitUp_Activated("", e);
                        SW.SetFunctionalrights("HR", "Loan Splitup");
                        StrAction = "Update";
                        TxtEmployeeCode.Text = Convert.ToString(FlxSLoanSplitUp[CurrentRow, 1]);
                        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                        DisplayDtTable(TxtEmployeeCode.Text, Convert.ToString(FlxSLoanSplitUp[CurrentRow, 3]), "Select");
                        TpLoanSplitUp.SelectedTab = Add;
                        BtnSubmit.Focus();
                        TxtEffectiveDate.Enabled = false;
                        DTP5.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (FlxSLoanSplitUp.ColSel == 6)
                    {
                        // FrmLoanSplitUp_Activated("", e);0.
                        SW.SetFunctionalrights("HR", "Loan Splitup");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();                           
                            DeleteDtData = BL.SelectLoanSplitUp(Convert.ToString(FlxSLoanSplitUp[CurrentRow, 1]), Convert.ToString(FlxSLoanSplitUp[CurrentRow, 3]), "Delete");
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
                            TxtEffectiveDate.Enabled = true;
                            DTP5.Enabled = true;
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

        private void GrdLoanSplitUp_RowPrePaint(object sender, DataGridViewRowPrePaintEventArgs e)
        {

        }

    }
}