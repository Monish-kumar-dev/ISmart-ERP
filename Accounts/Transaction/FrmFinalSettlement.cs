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
    public partial class FrmFinalSettlement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IncNo;
        DataTable dt = new DataTable();

        public FrmFinalSettlement()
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

        private void FrmFinalSettlement_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEarning);
                SW.SWRowHeaderNo(GrdEarning);
                SW.SWGridColor(GrdDeduction);
                SW.SWRowHeaderNo(GrdDeduction);
                SW.SWGridColor(GrdFinalSettlement);
                SW.SWRowHeaderNo(GrdFinalSettlement);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtEmployeeName.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmFinalSettlement_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void FrmFinalSettlement_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmFinalSettlement_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Final Settlement", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Final Settlement", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                if (TxtFinalSettlentNo.Text == "")
                {
                    MessageBox.Show("Final Settlement No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtFinalSettlentNo.Focus();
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    digit();
                    GrdEarning.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    TxtEmployeeName.Focus();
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

        private void digit()
        {
            if (TxtCurrentMonthSalary.Text == "") TxtCurrentMonthSalary.Text = "0.00";
            if (TxtPendingLoan.Text == "") TxtPendingLoan.Text = "0.00";
            if (TxtBalanceCL.Text == "") TxtBalanceCL.Text = "0.00";
            if (TxtTotalEarnings.Text == "") TxtTotalEarnings.Text = "0.00";
            if (TxtTotalDeductions.Text == "") TxtTotalDeductions.Text = "0.00";
            if (TxtBalancetobePaid.Text == "") TxtBalancetobePaid.Text = "0.00";
        }

        private void SubTotal()
        {
            try
            {
                Double _Amount, TotalAmt;
                _Amount = 0; TotalAmt = 0;

                for (int i = 0; i < GrdEarning.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdEarning.Rows[i].Cells[2].Value);
                    TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                }
                TxtTotalEarnings.Text = (TotalAmt.ToString());
                CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SubTotal1()
        {
            try
            {
                Double _Amount, TotalAmt;
                _Amount = 0; TotalAmt = 0;

                for (int i = 0; i < GrdDeduction.RowCount - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdDeduction.Rows[i].Cells[2].Value);
                    TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                }
                TxtTotalDeductions.Text = (TotalAmt.ToString());
                CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateTotal()
        {
            try
            {
                digit();
                TxtBalancetobePaid.Text = (Convert.ToDouble(TxtTotalEarnings.Text) - Convert.ToDouble(TxtTotalDeductions.Text)).ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                IncNo = SW.SWGetMaxCode("Tbl_FinalSettlementHt", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtFinalSettlentNo.Text = "FS" + Convert.ToString(String.Format("{0:D4}", IncNo));
                TxtFinalSettlementDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountingYear.Text = MdlAuto.StrAccYear;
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
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertFinalSettlement(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertFinalSettlement(StrFlagtype);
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

        private void InsertFinalSettlement(String Type)
        {
            try
            {
                if (Type == "Insert")
                {
                    CodeGen();
                }
                DataTable Data = new DataTable();
                DataTable DataAllocate = new DataTable();
                DataRow Datarow = null;
                Data.Columns.Add(new DataColumn("FinalSettlementNo", typeof(String)));
                Data.Columns.Add(new DataColumn("Descriptions", typeof(String)));
                Data.Columns.Add(new DataColumn("Details", typeof(String)));
                Data.Columns.Add(new DataColumn("Amount", typeof(Double)));
                Data.Columns.Add(new DataColumn("Remarks", typeof(String)));
                Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DataTable Data1 = new DataTable();
                DataTable DataAllocate1 = new DataTable();
                DataRow Datarow1 = null;
                Data1.Columns.Add(new DataColumn("FinalSettlementNo", typeof(String)));
                Data1.Columns.Add(new DataColumn("Descriptions", typeof(String)));
                Data1.Columns.Add(new DataColumn("Details", typeof(String)));
                Data1.Columns.Add(new DataColumn("Amount", typeof(Double)));
                Data1.Columns.Add(new DataColumn("Remarks", typeof(String)));
                Data1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdEarning.Rows.Count - 1; i++)
                {
                    Datarow = Data.NewRow();
                    Datarow["FinalSettlementNo"] = TxtFinalSettlentNo.Text + '/' + TxtAccountingYear.Text;
                    Datarow["Descriptions"] = GrdEarning.Rows[i].Cells[0].Value;
                    Datarow["Details"] = GrdEarning.Rows[i].Cells[1].Value;
                    Datarow["Amount"] = GrdEarning.Rows[i].Cells[2].Value;
                    Datarow["Remarks"] = GrdEarning.Rows[i].Cells[3].Value;
                    Datarow["SlNo"] = i + 1;
                    Data.Rows.Add(Datarow);
                    DataAllocate = Data;
                }

                for (int i = 0; i < GrdDeduction.Rows.Count - 1; i++)
                {
                    Datarow1 = Data1.NewRow();
                    Datarow1["FinalSettlementNo"] = TxtFinalSettlentNo.Text + '/' + TxtAccountingYear.Text;
                    Datarow1["Descriptions"] = GrdDeduction.Rows[i].Cells[0].Value;
                    Datarow1["Details"] = GrdDeduction.Rows[i].Cells[1].Value;
                    Datarow1["Amount"] = GrdDeduction.Rows[i].Cells[2].Value;
                    Datarow1["Remarks"] = GrdDeduction.Rows[i].Cells[3].Value;
                    Datarow1["SlNo"] = i + 1;
                    Data1.Rows.Add(Datarow1);
                    DataAllocate1 = Data1;
                }
                dt = BL.FinalSettlement(TxtFinalSettlentNo.Text + '/' + TxtAccountingYear.Text, TxtFinalSettlementDate.Text, IncNo,
                    TxtAccountingYear.Text, TxtEmployeeCode.Text, TxtDesignationCode.Text, Convert.ToDouble(TxtCurrentMonthSalary.Text),
                    Convert.ToDouble(TxtPendingLoan.Text), Convert.ToDouble(TxtBalanceCL.Text), Convert.ToDouble(TxtTotalEarnings.Text),
                    Convert.ToDouble(TxtTotalDeductions.Text), Convert.ToDouble(TxtBalancetobePaid.Text), SWOT_MFG.MdlAuto.StrUserName,
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DataAllocate, DataAllocate1);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    digit();
                    GrdEarning.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    CodeGen();
                    TxtEmployeeCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                String StrSql = "", Where = "where";
                switch (_strOpt)
                {
                    case "Employee":
                        SW.SWComSearch("Select EmployeeCode,EmployeeName,A.DesignationCode,DesignationName From Tbl_EmployeeMaster A,Tbl_DesignationMaster B where A.DesignationCode=B.DesignationCode and EmployeeCode not in (Select EmployeeCode from Tbl_FinalSettlementHt)", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "A.DesignationCode", "Designation Code", "DesignationName", "Designation Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "FinalSettlement":
                        if (TxtFrom.Text == "" || TxtTo.Text == "")
                        {
                            if (TxtSEmployeeCode.Text == "")
                            {
                                StrSql = "Select Distinct FinalSettlementNo,FinalSettlementDate,A.EmployeeCode,B.EmployeeName From Tbl_FinalSettlementHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            if (TxtSEmployeeCode.Text != "")
                            {
                                StrSql = "Select Distinct FinalSettlementNo,FinalSettlementDate,A.EmployeeCode,B.EmployeeName From Tbl_FinalSettlementHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A. AccountYear='" + MdlAuto.StrAccYear + "' AND A.EmployeeCode='" + TxtSEmployeeCode.Text + "' ";
                            }
                        }
                        else
                        {
                            if (TxtSEmployeeCode.Text == "")
                            {
                                StrSql = "Select Distinct FinalSettlementNo,FinalSettlementDate,A.EmployeeCode,B.EmployeeName From Tbl_FinalSettlementHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.AccountYear='" + MdlAuto.StrAccYear + "' AND FinalSettlementDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                            }
                            if (TxtSEmployeeCode.Text != "")
                            {
                                StrSql = "Select Distinct FinalSettlementNo,FinalSettlementDate,A.EmployeeCode,B.EmployeeName From Tbl_FinalSettlementHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.AccountYear='" + MdlAuto.StrAccYear + "' AND A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and FinalSettlementDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                            }
                        }
                        SW.SWComSearch(StrSql, "FinalSettlement", "FinalSettlementNo", "FinalSettlementDate", this, "" + Where + "", "Final Settlement No", "Final Settlement Date", "DESC", "A.EmployeeCode", "Employee Code", "B.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");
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
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Employee":
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                        TxtDesignationCode.Text = FrmView.ListSubVar1;
                        TxtDesignationName.Text = FrmView.ListSubVar2;
                        TxtCurrentMonthSalary.Focus();
                        break;

                    case "FinalSettlement":
                        TxtSEmployeeCode.Text = FrmView.ListSubVar1;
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtEmployeeName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
             try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtEmployeeName_Leave(object sender, EventArgs e)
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

        private void TxtEmployeeName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text != "")
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    con.Open();
                    string qry1 = "USPI_ADDLeaveDays '" + TxtAccountingYear.Text + "'";
                    SqlDataAdapter daa = new SqlDataAdapter(qry1, con);
                    con.Close();
                    TxtBalanceCL.Text = "0";
                    string format1 = "yyyy-MM-dd HH:mm:ss";
                    string date1 = TxtFinalSettlementDate.Text;
                    DateTime a1 = Convert.ToDateTime(date1);
                    string b1 = a1.ToString(format1);
                    DataTable dt = new DataTable();
                    String LeaveType = "Annual Leave";
                   // dt = BL.DeleteFinalSettlement(LeaveType,"TxtEmpName",TxtAccountingYear.Text,TxtEmployeeCode.Text,b1);
                    con = SW.SwotConnection();
                    con.Open();
                    SqlDataAdapter da = new SqlDataAdapter("USPS_Leavedayscalculation '" + LeaveType + "','" + TxtEmployeeCode.Text + "','" + b1 + "','" + TxtAccountingYear.Text + "'", con);
                    da.Fill(dt);
                    con.Close();
                    DataView dataView = new DataView(dt, "LeaveType='" + LeaveType + "'", "", DataViewRowState.CurrentRows);
                    if (dataView.Count > 0)
                    {
                        if (Convert.ToDouble(dataView[0][9]) < 0)
                        {
                            TxtBalanceCL.Text = "0";
                        }
                        else
                        {
                            TxtBalanceCL.Text = dataView[0][9].ToString();
                        }
                    }
                    TxtPendingLoan.Text = SW.SWGet_SumQty("Balance", "ViwLoanCalculation", "EmployeeCode", TxtEmployeeCode.Text);
                    String MonthName = Convert.ToDateTime(TxtFinalSettlementDate.Text).ToString("MMM");
                    TxtCurrentMonthSalary.Text = SW.SWGetTblFld("NetAmount", "Tbl_SalaryProcess", "EmployeeCode", TxtEmployeeCode.Text, "PMonth", MonthName, "PYear", Convert.ToDateTime(TxtFinalSettlementDate.Text).ToString("yyyy"));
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

        private void GrdEarning_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdEarning.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;

                if (Convert.ToString(GrdEarning.CurrentRow.Cells[0].Value) == "" || GrdEarning.CurrentRow.Cells[0].Value == null)
                {
                    GrdEarning.CurrentRow.Cells[1].ReadOnly = true;
                    GrdEarning.CurrentRow.Cells[2].ReadOnly = true;
                    GrdEarning.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdEarning.CurrentRow.Cells[1].ReadOnly = false;
                    GrdEarning.CurrentRow.Cells[2].ReadOnly = false;
                    GrdEarning.CurrentRow.Cells[3].ReadOnly = false;
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEarning_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEarning_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEarning_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdEarning, 0, 13);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdEarning);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdEarning.Rows.Insert(GrdEarning.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdEarning);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEarning_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEarning);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEarning_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEarning);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdDeduction.RowCount > 1)
                {
                    LblDeleteRow1.Visible = true;
                }
                else
                {
                    LblDeleteRow1.Visible = false;
                }
                LblInsertRow1.Visible = true;

                if (Convert.ToString(GrdDeduction.CurrentRow.Cells[0].Value) == "" || GrdDeduction.CurrentRow.Cells[0].Value == null)
                {
                    GrdDeduction.CurrentRow.Cells[1].ReadOnly = true;
                    GrdDeduction.CurrentRow.Cells[2].ReadOnly = true;
                    GrdDeduction.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdDeduction.CurrentRow.Cells[1].ReadOnly = false;
                    GrdDeduction.CurrentRow.Cells[2].ReadOnly = false;
                    GrdDeduction.CurrentRow.Cells[3].ReadOnly = false;
                }
                SubTotal1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInsertRow1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDeduction, 0, 13);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdDeduction);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDeduction.Rows.Insert(GrdDeduction.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtFrom);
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtFrom.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                 if (TxtFrom.Text == "" || TxtTo.Text == "")
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged", "", "", "");
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged1", "", "", "");
                    }
                }
                else
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged2","",TxtFrom.Text,TxtTo.Text);
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged3", "", TxtFrom.Text, TxtTo.Text);
                    }
                }
                GrdFinalSettlement.Rows.Clear();
                if (dt.Rows.Count>0)
                {
                   for(int i=0;i<dt.Rows.Count;i++)
                    {
                        GrdFinalSettlement.Rows.Add();
                        GrdFinalSettlement.Rows[i].Cells[0].Value = dt.Rows[i]["FinalSettlementNo"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FinalSettlementDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdFinalSettlement.Rows[i].Cells[2].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeName"].ToString();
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text == "" || TxtTo.Text == "")
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged", "", "", "");
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged1", "", "", "");
                    }
                }
                else
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged2", "", TxtFrom.Text, TxtTo.Text);
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged3", "", TxtFrom.Text, TxtTo.Text);
                    }
                }
                GrdFinalSettlement.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdFinalSettlement.Rows.Add();
                        GrdFinalSettlement.Rows[i].Cells[0].Value = dt.Rows[i]["FinalSettlementNo"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FinalSettlementDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdFinalSettlement.Rows[i].Cells[2].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeName"].ToString();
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtTo);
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FinalSettlement");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtSEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSEmployeeCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("FinalSettlement");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtSEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FinalSettlement");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FinalSettlement");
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

        private void TxtSEmployeeCode_Leave(object sender, EventArgs e)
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
                if (TxtFrom.Text == "" || TxtTo.Text == "")
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged", "", "", "");
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged1", "", "", "");
                    }
                }
                else
                {
                    if (TxtSEmployeeCode.Text == "")
                    {
                        dt = BL.DeleteFinalSettlement("", "TextChanged2","",TxtFrom.Text,TxtTo.Text);
                    }
                    if (TxtSEmployeeCode.Text != "")
                    {
                        dt = BL.DeleteFinalSettlement(TxtSEmployeeCode.Text, "TextChanged3", "", TxtFrom.Text, TxtTo.Text);
                    }
                }
                GrdFinalSettlement.Rows.Clear();
                if (dt.Rows.Count>0)
                {
                   for(int i=0;i<dt.Rows.Count;i++)
                    {
                        GrdFinalSettlement.Rows.Add();
                        GrdFinalSettlement.Rows[i].Cells[0].Value = dt.Rows[i]["FinalSettlementNo"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FinalSettlementDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdFinalSettlement.Rows[i].Cells[2].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeName"].ToString();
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

        private void FillGrid()
        {
            try
            {
                GrdFinalSettlement.Rows.Clear();
                dt = BL.DeleteFinalSettlement("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdFinalSettlement.Rows.Add();
                        GrdFinalSettlement.Rows[i].Cells[0].Value = dt.Rows[i]["FinalSettlementNo"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FinalSettlementDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdFinalSettlement.Rows[i].Cells[2].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdFinalSettlement.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeName"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                digit();
                GrdEarning.Rows.Clear();
                GrdDeduction.Rows.Clear();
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

        private void TbCtrlProject_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlProject.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    digit();
                    GrdEarning.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdEarning.Rows.Clear();
                        GrdDeduction.Rows.Clear();
                        CodeGen();
                        TxtEmployeeCode.Focus();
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

        private void GrdFinalSettlement_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdFinalSettlement.CurrentCell.ColumnIndex == 4)
                    {
                        FrmFinalSettlement_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        String[] Sps = Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value).Split('/');
                        TxtFinalSettlentNo.Text = Sps[0];
                        TxtAccountingYear.Text = Sps[1];
                        TxtFinalSettlementDate.Text = Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable("SelectHt");
                        DisplayDtEaring("SelectEarning");
                        DisplayDtDeduction("SelectDeduction");
                        TxtEmployeeCode.Focus();
                        TbCtrlProject.SelectedTab = Add;
                    }
                    else if (GrdFinalSettlement.CurrentCell.ColumnIndex == 5)
                    {
                        FrmFinalSettlement_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            digit();
                            GrdEarning.Rows.Clear();
                            GrdDeduction.Rows.Clear();
                            SW.SWFormButtonStatus(this, "Save");
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteFinalSettlement(Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value), "Delete","","","");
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

        private void GrdFinalSettlement_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFinalSettlement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFinalSettlement_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFinalSettlement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String Type)
        {
            try
            {
                String FinalSettlementNo = Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value);
                dt = BL.DeleteFinalSettlement(FinalSettlementNo, "SelectHt", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    IncNo = Convert.ToInt16(dt.Rows[0]["IncNo"].ToString());
                    TxtAccountingYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtEmployeeCode.Text = dt.Rows[0]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[0]["EmployeeCode"].ToString());
                    TxtDesignationCode.Text = dt.Rows[0]["DesignationCode"].ToString();
                    TxtDesignationName.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", dt.Rows[0]["DesignationCode"].ToString());
                    TxtCurrentMonthSalary.Text = dt.Rows[0]["CurrentMonthSalary"].ToString();
                    TxtPendingLoan.Text = dt.Rows[0]["PendingLoan"].ToString();
                    TxtBalanceCL.Text = dt.Rows[0]["BalanceCL"].ToString();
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

        public void DisplayDtEaring(String Type)
        {
            try
            {
                GrdEarning.Rows.Clear();
                String FinalSettlementNo = Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value);
                dt = BL.DeleteFinalSettlement(FinalSettlementNo, "SelectEarings", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdEarning.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdEarning.Rows.Add();
                        GrdEarning.Rows[i].Cells[0].Value = dt.Rows[i]["Descriptions"].ToString();
                        GrdEarning.Rows[i].Cells[1].Value = dt.Rows[i]["Details"].ToString();
                        GrdEarning.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                        GrdEarning.Rows[i].Cells[3].Value = dt.Rows[i]["Remarks"].ToString();
                    }
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtDeduction(String Type)
        {
            try
            {
                GrdDeduction.Rows.Clear();
                String FinalSettlementNo = Convert.ToString(GrdFinalSettlement.CurrentRow.Cells[0].Value);
                dt = BL.DeleteFinalSettlement(FinalSettlementNo, "SelectDeductions", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdDeduction.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDeduction.Rows.Add();
                        GrdDeduction.Rows[i].Cells[0].Value = dt.Rows[i]["Descriptions"].ToString();
                        GrdDeduction.Rows[i].Cells[1].Value = dt.Rows[i]["Details"].ToString();
                        GrdDeduction.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                        GrdDeduction.Rows[i].Cells[3].Value = dt.Rows[i]["Remarks"].ToString();
                    }
                }
                SubTotal1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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
    }
}
