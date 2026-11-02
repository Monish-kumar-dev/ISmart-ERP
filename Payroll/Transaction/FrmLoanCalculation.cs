using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Collections;

namespace SWOT_MFG
{
    public partial class FrmLoanCalculation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        String TmpInc;
        DataTable dt = new DataTable();
        int _intIncNo;
        SqlConnection con;
        SqlCommand cmd;


        public FrmLoanCalculation()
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

        private void FrmLoanCalculation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLoanCalculation);
                SW.SWRowHeaderNo(GrdLoanCalculation);
                SW.SWGridColor(GrdSLoanCalculation);
                SW.SWRowHeaderNo(GrdSLoanCalculation);
                SW.SetFunctionalrights("HR", "Loan Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ShowCurrentMonthYear();
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
               // FillGrid();
                CmbMonth.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ShowCurrentMonthYear()
        {
            String sMonth = DateTime.Now.ToString("MM");
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;
            switch (sMonth)
            {
                case "01":
                    CmbMonth.SelectedIndex = 0;
                    break;
                case "02":
                    CmbMonth.SelectedIndex = 1;
                    break;
                case "03":
                    CmbMonth.SelectedIndex = 2;
                    break;
                case "04":
                    CmbMonth.SelectedIndex = 3;
                    break;
                case "05":
                    CmbMonth.SelectedIndex = 4;
                    break;
                case "06":
                    CmbMonth.SelectedIndex = 5;
                    break;
                case "07":
                    CmbMonth.SelectedIndex = 6;
                    break;
                case "08":
                    CmbMonth.SelectedIndex = 7;
                    break;
                case "09":
                    CmbMonth.SelectedIndex = 8;
                    break;
                case "10":
                    CmbMonth.SelectedIndex = 9;
                    break;
                case "11":
                    CmbMonth.SelectedIndex = 10;
                    break;
                case "12":
                    CmbMonth.SelectedIndex = 11;
                    break;
            }
        }

        private void FrmLoanCalculation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLoanCalculation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Loan Calculation");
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
            System.Data.DataTable dt = new System.Data.DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            DtData.Columns.Add(new DataColumn("PreparedBy", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalLoan", typeof(Double)));
            DtData.Columns.Add(new DataColumn("LoanRequestNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("LoanRequestDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("LoanAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Balance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EMI", typeof(Double)));
            DtData.Columns.Add(new DataColumn("CurrentMonthPay", typeof(Double)));
            DtData.Columns.Add(new DataColumn("CurrentBalance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("LoanNo", typeof(String)));
            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdLoanCalculation.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PMonth"] = Convert.ToString(CmbMonth.Text);
                DRow["PYear"] = Convert.ToString(TxtYear.Text);
                DRow["Type"] = Convert.ToString(CmbType.Text);
                DRow["PreparedBy"] = Convert.ToString(TxtEmployeeCode.Text);
                DRow["TotalLoan"] = Convert.ToDouble(TxtTotalLoan.Text);
                DRow["LoanRequestNo"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[0].Value);
                DRow["LoanRequestDate"] = Convert.ToDateTime(GrdLoanCalculation.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                String Employeecode;
                Employeecode = SW.SWGet_Name("Employeecode", "Tbl_employeemaster", "Employeecode", Convert.ToString(GrdLoanCalculation.Rows[i].Cells[2].Value));
                DRow["EmployeeCode"] = Employeecode; //Convert.ToString(GrdLoanCalculation.Rows[i].Cells[2].Value);
                DRow["LoanAmount"] = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[4].Value);
                DRow["Balance"] = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[5].Value);
                DRow["EMI"] = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[6].Value);
                DRow["CurrentMonthPay"] = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[7].Value);
                DRow["CurrentBalance"] = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[8].Value);
                DRow["Remarks"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[9].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                if (CmbType.Text == "LOAN ADJUSTMENT")
                {
                    DRow["IncNo"] = Convert.ToInt16(txtLoanNo.Text);
                }
                else
                {
                    DRow["IncNo"] = i;
                }
                DRow["LoanNo"] = txtLoanNo.Text;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt = BL.LoanCalculation(CmbMonth.Text, TxtYear.Text, Type, DtAllocate, CmbType.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdLoanCalculation.Rows.Clear();
                SW.SetFunctionalrights("HR", "Loan Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Enabled = true;
                CmbType.Enabled = true;
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                CmbMonth.Focus();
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
                    if (SW.SWGridValidate(GrdLoanCalculation))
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
                    SW.SetFunctionalrights("HR", "Loan Calculation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdLoanCalculation.Rows.Clear();
                    StrAction = "Save";
                    TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                    CmbMonth.Enabled = true;
                    CmbType.Enabled = true;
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbMonth.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        //if (SW.ChkRepeatDataTwo("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
                        //{
                        //    MessageBox.Show("Already salary process done for this month", CompanyName);
                        //    CmbMonth.SelectedIndex = -1;
                        //    CmbMonth.Focus();
                        //    return;
                        //}
                        //if (SW.ChkRepeatDataTwo("Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
                        //{
                        //    MessageBox.Show("Already process for this month", CompanyName);
                        //    CmbMonth.SelectedIndex = -1;
                        //    CmbMonth.Focus();
                        //    return;
                        //}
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {
                        if (StrAction == "Save")
                        {
                            //if (SW.ChkRepeatDataTwo("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
                            //{
                            //    MessageBox.Show("Already salary process done for this month", CompanyName);
                            //    CmbMonth.SelectedIndex = -1;
                            //    CmbMonth.Focus();
                            //    return;
                            //}
                            //if (SW.ChkRepeatDataTwo("Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
                            //{
                            //    MessageBox.Show("Already process for this month", CompanyName);
                            //    CmbMonth.SelectedIndex = -1;
                            //    CmbMonth.Focus();
                            //    return;
                            //}
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtYear.Clear();
                        TxtYear.Focus();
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

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    e.Handled = true;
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtYear.Text, e);
                }
                else
                {
                    e.Handled = true;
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

        private void TpLoanCalculation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpLoanCalculation.SelectedTab.Text == "Edit")
                {
                    CmbEditType.SelectedIndex = 0;
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CmbMonth.SelectedIndex = -1;
                    CmbSMonth.SelectedIndex = -1;
                    GrdLoanCalculation.Rows.Clear();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        CmbMonth.Enabled = true;
                        ShowCurrentMonthYear();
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

        private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtSYear.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbSMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSMonth.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    if (TxtSYear.Text == "")
                    {
                        //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PMonth='" + CmbSMonth.Text + "'";
                        dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", CmbSMonth.Text, CmbEditType.Text, "SelectedIndexChanged1");
                    }
                    else
                    {
                        //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PMonth='" + CmbSMonth.Text + "' and PYear='" + TxtSYear.Text + "'";
                        dt = BL.SelectLoanCalculation(CmbEditType.Text, "", CmbSMonth.Text, TxtSYear.Text, "SelectedIndexChanged2");
                       // dt = BL.SelectLoanCalculation(CmbSMonth.Text, TxtSYear.Text, CmbSMonth.Text, "", "SelectedIndexChanged2");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    //        FlexLoanCal.Rows.Count = 1;
                    //DataTable dt = new DataTable();
                    if (CmbEditType.Text == "SALARY EMI")
                    {
                        //GrdLoanCalculation.Columns[3].Visible = false;
                        FlexLoanCal.Rows.Count = 1;
                        //dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "Fill");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlexLoanCal.Rows.Add();
                                FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                                FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                                FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                            }
                        }
                    }
                    else
                    {
                        FlexLoanCal.Rows.Count = 1;
                        //   dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "FillLoan");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlexLoanCal.Rows.Add();
                                FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                                FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                                FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                                FlexLoanCal[i + 1, 4] = dt.Rows[i]["EmployeeName"].ToString();
                                FlexLoanCal[i + 1, 7] = dt.Rows[i]["LoanNo"].ToString();

                            }
                        }
                    }
                    FlexLoanCal.ClearFilter(1);
                    FlexLoanCal.ClearFilter(2);
                    FlexLoanCal.ClearFilter(3);
                    FlexLoanCal.ClearFilter(4);
                    FlexLoanCal.ClearFilter(7);
                    SW.SWRowHeaderNocomp(FlexLoanCal);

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

        private void TxtSYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSYear.Text != "")
                {
                    if (TxtSYear.Text.Length == 4)
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        String StrSql = "";
                        if (CmbSMonth.Text == "")
                        {
                            //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PYear='" + TxtSYear.Text + "'";
                            dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", CmbEditType.Text, TxtSYear.Text, "Validated1");
                        }
                        else
                        {
                            //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PYear='" + TxtSYear.Text + "' and PMonth='" + CmbSMonth.Text + "'";
                            dt = BL.SelectLoanCalculation(CmbEditType.Text, "", CmbSMonth.Text, TxtSYear.Text, "Validated2");
                        }
                        if (CmbEditType.Text == "SALARY EMI")
                        {
                            FlexLoanCal.Rows.Count = 1;
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexLoanCal.Rows.Add();
                                    FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                                    FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                                    FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                                }
                            }
                        }
                        else
                        {
                            FlexLoanCal.Rows.Count = 1;
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexLoanCal.Rows.Add();
                                    FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                                    FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                                    FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                                    FlexLoanCal[i + 1, 4] = dt.Rows[i]["EmployeeName"].ToString();
                                    FlexLoanCal[i + 1, 7] = dt.Rows[i]["LoanNo"].ToString();

                                }
                            }
                        }
                        FlexLoanCal.ClearFilter(1);
                        FlexLoanCal.ClearFilter(2);
                        FlexLoanCal.ClearFilter(3);
                        FlexLoanCal.ClearFilter(4);
                        FlexLoanCal.ClearFilter(7);
                        SW.SWRowHeaderNocomp(FlexLoanCal);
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
                CmbSMonth.SelectedIndex = -1;
                TxtSYear.Clear();
                CmbEditType.SelectedIndex = 0;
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

        private void FillGrid()
        {
            //GrdSLoanCalculation.Rows.Clear();
            //DataTable dt = new DataTable();
            //if (CmbEditType.Text == "SALARY EMI")
            //{
            //    //GrdLoanCalculation.Columns[3].Visible = false;

            //    dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "Fill");
            //    if (dt.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < dt.Rows.Count; i++)
            //        {
            //            GrdSLoanCalculation.Rows.Add();
            //            GrdSLoanCalculation.Rows[i].Cells[0].Value = dt.Rows[i]["PMonth"].ToString();
            //            GrdSLoanCalculation.Rows[i].Cells[1].Value = dt.Rows[i]["PYear"].ToString();
            //            GrdSLoanCalculation.Rows[i].Cells[2].Value = dt.Rows[i]["Type"].ToString();
            //        }
            //    }
            FlexLoanCal.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (CmbEditType.Text == "SALARY EMI")
            {
                //GrdLoanCalculation.Columns[3].Visible = false;

                dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "Fill");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlexLoanCal.Rows.Add();
                        FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                        FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                        FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                        FlexLoanCal[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        //SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", dt.Rows[i]["EmployeeCode"].ToString());
                 
                    }
                }
            }
            else
            {
                //GrdLoanCalculation.Columns[3].Visible = true;

                //dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "FillLoan");
                //if (dt.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        GrdSLoanCalculation.Rows.Add();
                //        GrdSLoanCalculation.Rows[i].Cells[0].Value = dt.Rows[i]["PMonth"].ToString();
                //        GrdSLoanCalculation.Rows[i].Cells[1].Value = dt.Rows[i]["PYear"].ToString();
                //        GrdSLoanCalculation.Rows[i].Cells[2].Value = dt.Rows[i]["Type"].ToString();
                //        GrdSLoanCalculation.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeName"].ToString();
                //        GrdSLoanCalculation.Rows[i].Cells[6].Value = dt.Rows[i]["LoanNo"].ToString();

                //    }
                //}
                dt = BL.SelectLoanCalculation(MdlAuto.StrAccYear, "", "", "", "FillLoan");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlexLoanCal.Rows.Add();
                        FlexLoanCal[i + 1, 1] = dt.Rows[i]["PMonth"].ToString();
                        FlexLoanCal[i + 1, 2] = dt.Rows[i]["PYear"].ToString();
                        FlexLoanCal[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                        FlexLoanCal[i + 1, 4] = dt.Rows[i]["EmployeeName"].ToString();
                        FlexLoanCal[i + 1, 7] = dt.Rows[i]["LoanNo"].ToString();

                    }
                }
            }
            FlexLoanCal.ClearFilter(1);
            FlexLoanCal.ClearFilter(2);
            FlexLoanCal.ClearFilter(3);
            FlexLoanCal.ClearFilter(4);
            FlexLoanCal.ClearFilter(7);
            SW.SWRowHeaderNocomp(FlexLoanCal);
        }

        private void GrdSLoanCalculation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLoanCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLoanCalculation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLoanCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLoanCalculation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLoanCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLoanCalculation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLoanCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Month, String Year, String Type, string LoanType, string LoanNo)
        {

            GrdLoanCalculation.Rows.Clear();
            System.Data.DataTable SelectDtData = new System.Data.DataTable();
            SelectDtData = BL.SelectLoanCalculation(Month, Year, LoanNo, LoanType, Type);
            if (Type == "SALARY EMI")
            {
                GrdLoanCalculation.Columns[7].HeaderText = "Current Month Pay";
            }
            else
            {
                GrdLoanCalculation.Columns[7].HeaderText = "Adjustment Amount";
            }
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdLoanCalculation.Rows.Add();
                    GrdLoanCalculation.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["LoanRequestNo"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLoanCalculation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[3].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());//SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    GrdLoanCalculation.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["LoanAmount"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["Balance"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["EMI"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["CurrentMonthPay"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["CurrentBalance"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["Remarks"].ToString();
                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {            
            try
            {
             
                DataTable dtchk = new DataTable();
                //dtchk = BL.SelectLoanCalculation("", TxtYear.Text, "", "", "chk");
                 
                //int month = CmbMonth.SelectedIndex +1;
                //if ( dtchk.Rows[0]["counts"].ToString () != "")
                //{
                //    if (month <= int.Parse(dtchk.Rows[0]["counts"].ToString()))
                //    {
                //        GrdLoanCalculation.Rows.Clear();
                //        TxtTotalLoan.Clear();
                //        MessageBox.Show("Already Processed", SW.strCompanyName);
                //        return;
                //    }
                //}

                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ValidateForm(this))
                    {
                        if (CmbType.Text != "")
                        {
                            if (CmbType.Text == "SALARY EMI")
                            {

                                GrdLoanCalculation.Rows.Clear();
                                String Type = CmbType.Text;
                                int MonthNo = CmbMonth.SelectedIndex + 1;
                                string Year = Convert.ToString(TxtYear.Text);
                                System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                                GrdLoanCalculation.Columns[7].HeaderText = "Current Month Pay";
                                DtDataSelect = BL.SelectLoanCalculation("", "", "", "", "SelectLoan");

                                int rowcount = 0;
                                for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                                {
                                    GrdLoanCalculation.Rows.Add();
                                    GrdLoanCalculation.Rows[i].Cells[0].Value = DtDataSelect.Rows[i]["LoanRequestNo"].ToString();
                                    GrdLoanCalculation.Rows[i].Cells[1].Value = Convert.ToDateTime(DtDataSelect.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLoanCalculation.Rows[i].Cells[2].Value = DtDataSelect.Rows[i]["EmployeeCode"].ToString();
                                    GrdLoanCalculation.Rows[i].Cells[3].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Rows[i]["EmployeeCode"].ToString());
                                      //  SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", DtDataSelect.Rows[i]["EmployeeCode"].ToString());
                                    GrdLoanCalculation.Rows[i].Cells[4].Value = DtDataSelect.Rows[i]["LoanAmount"].ToString();
                                    GrdLoanCalculation.Rows[i].Cells[5].Value = DtDataSelect.Rows[i]["Balance"].ToString();
                                    GrdLoanCalculation.Rows[i].Cells[6].Value = DtDataSelect.Rows[i]["EMI"].ToString();
                                    GrdLoanCalculation.Rows[i].Cells[7].Value = DtDataSelect.Rows[i]["EMI"].ToString();
                                    rowcount++;
                                }
                                TotalCalculation();


                            }
                            else
                            {
                                if (TxtEmpName.Text != "")
                                {
                                    GrdLoanCalculation.Rows.Clear();
                                    String Type = CmbType.Text;
                                    int MonthNo = CmbMonth.SelectedIndex + 1;
                                    string Year = Convert.ToString(TxtYear.Text);
                                    System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                                    GrdLoanCalculation.Columns[7].HeaderText = "Adjustment Amount";
                                    DtDataSelect = BL.SelectLoanCalculation("", "", "", TxtempCode.Text, "SelectEmpLoan");

                                    int rowcount = 0;
                                    for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                                    {
                                        GrdLoanCalculation.Rows.Add();
                                        GrdLoanCalculation.Rows[i].Cells[0].Value = DtDataSelect.Rows[i]["LoanRequestNo"].ToString();
                                        GrdLoanCalculation.Rows[i].Cells[1].Value = Convert.ToDateTime(DtDataSelect.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                        GrdLoanCalculation.Rows[i].Cells[2].Value = DtDataSelect.Rows[i]["EmployeeCode"].ToString();
                                        GrdLoanCalculation.Rows[i].Cells[3].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Rows[i]["EmployeeCode"].ToString());
                                            //SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", DtDataSelect.Rows[i]["EmployeeCode"].ToString());
                                        GrdLoanCalculation.Rows[i].Cells[4].Value = DtDataSelect.Rows[i]["LoanAmount"].ToString();
                                        GrdLoanCalculation.Rows[i].Cells[5].Value = DtDataSelect.Rows[i]["Balance"].ToString();
                                        GrdLoanCalculation.Rows[i].Cells[6].Value = DtDataSelect.Rows[i]["EMI"].ToString();
                                        GrdLoanCalculation.Rows[i].Cells[7].Value = DtDataSelect.Rows[i]["EMI"].ToString();
                                        rowcount++;
                                    }
                                    TotalCalculation();

                                }
                                else
                                {
                                    MessageBox.Show("Please select the Employee Name", SW.strCompanyName);
                                    return;
                                }
                            }

                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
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

        private void TotalCalculation()
        {
            Double TotCurrentMonthPay = 0.00;
            for (int i = 0; i < GrdLoanCalculation.Rows.Count; i++)
            {
                Double CurrentMonthPay = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[7].Value);
                Double Balance = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[5].Value);
                GrdLoanCalculation.Rows[i].Cells[8].Value = Balance - CurrentMonthPay;
                TotCurrentMonthPay = TotCurrentMonthPay + CurrentMonthPay;
            }
            TxtTotalLoan.Text = TotCurrentMonthPay.ToString();
        }

        private void GrdLoanCalculation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdLoanCalculation.CurrentCell.ColumnIndex == 7)
                {
                    for (int i = 0; i < GrdLoanCalculation.Rows.Count; i++)
                    {
                        Double CurrentMonthPay = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[7].Value);
                        Double Balance = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[5].Value);
                        if (CurrentMonthPay > Balance)
                        {
                            MessageBox.Show("Current Month Pay should not be greater then balance", CompanyName);
                            GrdLoanCalculation.Rows[i].Cells[7].Value = 0.00;
                        }
                    }
                }
                TotalCalculation();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLoanCalculation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Calculation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Calculation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "LOAN ADJUSTMENT")
            {
                label3.Visible = true;
                TxtempCode.Visible = true;
                TxtEmpName.Visible = true;
                label4.Visible = true;
                AutoCustomerCode();
            }
            else
            {
                label3.Visible = false;
                TxtempCode.Visible = false;
                TxtEmpName.Visible = false;
                label4.Visible = false;
                TxtempCode.Clear();
                TxtEmpName.Clear();
            }
        }

        private void TxtEmpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EmpName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanCal");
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

        private void TxtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmpName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanCal");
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

        private void TxtEmpName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EmpName");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanCal");
            FrmV.ShowDialog(this);
        }

        private void TxtEmpName_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void TxtEmpName_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EmpName":
                    SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName from ViwLoanCalculation A,tbl_employeemaster b where a.EmployeeCode=b.EmployeeCode and a.Balance>0  ", "EmpName", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EmpName":
                    TxtempCode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    break;

            }
        }

        private void AutoCustomerCode()
        {
            if (StrAction == "Save")
            {


                _intIncNo = SW.SWGetMaxCode("Tbl_LoanCalculation", "IncNo", "Type", "", "", CmbType.Text);
                txtLoanNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));

            }


        }

        private void CmbEditType_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
            GrdSLoanCalculation.Columns[3].Visible = !(CmbEditType.Text == "SALARY EMI");

        }

        private void Bprocess_Click(object sender, EventArgs e)
        {


        }
        private void GrdSLoanCalculation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSLoanCalculation.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmLoanCalculation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Loan Calculation");
                        StrAction = "Update";
                        CmbMonth.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[0].Value);
                        TxtYear.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[1].Value);
                        CmbType.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[2].Value);
                        TxtEmpName.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[3].Value);
                        if (TxtEmpName.Text != "")
                        {
                            TxtempCode.Text = SW.SWGetTblFld("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", TxtEmpName.Text, "", "", "", "");
                        }
                        else
                        {
                            TxtempCode.Text = "";
                        }
                        TxtEmployeeCode.Text = SW.SWGetTblFld("PreparedBy", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                        //CmbType.Text = SW.SWGetTblFld("Type", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                        if (Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[2].Value) == "SALARY EMI")
                        {
                            TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                            txtLoanNo.Text = "";
                        }
                        else
                        {
                            TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LoanNo", Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[6].Value));
                            txtLoanNo.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[6].Value);
                        }
                        TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                        DisplayDtTable(CmbMonth.Text, TxtYear.Text, "Select", CmbType.Text, txtLoanNo.Text);
                        TpLoanCalculation.SelectedTab = Add;
                        GrdLoanCalculation.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        CmbMonth.Enabled = false;
                        CmbType.Enabled = false;
                    }
                    else if (GrdSLoanCalculation.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmLoanCalculation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Loan Calculation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                            DeleteDtData = BL.SelectLoanCalculation(Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[0].Value), Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[1].Value), Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[2].Value), Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[6].Value), "Delete");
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
                            CmbType.Enabled = true;
                            CmbMonth.Enabled = true;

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


        private void FlexEditAtten_MouseClick(object sender, MouseEventArgs e)
        {
        }
        //flexloancal_mouseclick
        //try
        //    {
               
        //            if (FlexLoanCal.MouseRow > 0)
        //            {
        //                int selectedRow = FlexLoanCal.Row;
        //                if (selectedRow >= 1)
        //                {
                        
        //                if (Convert.ToString(FlexLoanCal[selectedRow, 1]) != "")
        //                      {
        //                          if (FlexLoanCal.ColSel == 5)
        //                          {
        //                              //FrmLoanCalculation_Activated("", e);
        //                              SW.SetFunctionalrights("HR", "Loan Calculation");
        //                              StrAction = "Update";
        //                              //CmbMonth.Text = Convert.ToString(FlexLoanCal.ColS[1]);
        //                              //TxtYear.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[1].Value);
        //                              //CmbType.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[2].Value);
        //                              //TxtEmpName.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[3].Value);
        //                              CmbMonth.Text = Convert.ToString(FlexLoanCal[selectedRow, 1]);
        //                              TxtYear.Text = Convert.ToString(FlexLoanCal[selectedRow, 2]);
        //                              CmbType.Text = Convert.ToString(FlexLoanCal[selectedRow, 3]);
        //                              TxtEmpName.Text = Convert.ToString(FlexLoanCal[selectedRow, 4]);
        //                              if (TxtEmpName.Text != "")
        //                              {
        //                                  TxtempCode.Text = SW.SWGetTblFld("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", TxtEmpName.Text, "", "", "", "");
        //                              }
        //                              else
        //                              {
        //                                  TxtempCode.Text = "";

        //                                  TxtEmployeeCode.Text = SW.SWGetTblFld("PreparedBy", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
        //                                  //CmbType.Text = SW.SWGetTblFld("Type", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
        //                              }
        //                              if (Convert.ToString(FlexLoanCal[selectedRow, 3]) == "SALARY EMI")
        //                              {
        //                                  TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
        //                                  txtLoanNo.Text = "";
        //                              }
        //                              else
        //                              {
        //                                  TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LoanNo", Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]));
        //                                  txtLoanNo.Text = Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]);
        //                              }
        //                              TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        //                              DisplayDtTable(CmbMonth.Text, TxtYear.Text, "Select", CmbType.Text, txtLoanNo.Text);
        //                              TpLoanCalculation.SelectedTab = Add;
        //                              GrdLoanCalculation.Focus();
        //                              SW.SWFormButtonStatus(this, "Update");
        //                              CmbMonth.Enabled = false;
        //                              CmbType.Enabled = false;
        //                          }
        //                          else if (FlexLoanCal.ColSel == 6)
        //                          {
        //                              //FrmLoanCalculation_Activated("", e);
        //                              SW.SetFunctionalrights("HR", "Loan Calculation");
        //                              if (MdlAuto.StrDelete == "0")
        //                              {
        //                                  MessageBox.Show("Delete not allowed", CompanyName);
        //                                  return;
        //                              }
        //                              if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //                              {
        //                                  String StrDeleteErrorResult;
        //                                  System.Data.DataTable DeleteDtData = new System.Data.DataTable();
        //                                  DeleteDtData = BL.SelectLoanCalculation(Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 1]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 2]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 3]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]), "Delete");
        //                                  StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
        //                                  if (StrDeleteErrorResult == "547")
        //                                  {
        //                                      MessageBox.Show("Referance Key Error", SW.strCompanyName);
        //                                  }
        //                                  else if (StrDeleteErrorResult == "No Error")
        //                                  {
        //                                      //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
        //                                  }
        //                                  else
        //                                  {
        //                                      MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
        //                                  }
        //                                  FillGrid();
        //                                  CmbType.Enabled = true;
        //                                  CmbMonth.Enabled = true;

        //                              }
        //                          }
        //                }
        //           }
        //        }
        //    }


        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        private void FlexLoanCal_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {

                if (FlexLoanCal.MouseRow > 0)
                {
                    int selectedRow = FlexLoanCal.Row;
                    if (selectedRow >= 1)
                    {

                        if (Convert.ToString(FlexLoanCal[selectedRow, 1]) != "")
                        {
                            if (FlexLoanCal.ColSel == 5)
                            {
                                //FrmLoanCalculation_Activated("", e);
                                SW.SetFunctionalrights("HR", "Loan Calculation");
                                StrAction = "Update";


                                //CmbMonth.Text = Convert.ToString(FlexLoanCal.ColS[1]);
                                //TxtYear.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[1].Value);
                                //CmbType.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[2].Value);
                                //TxtEmpName.Text = Convert.ToString(GrdSLoanCalculation.CurrentRow.Cells[3].Value);
                                CmbMonth.Text = Convert.ToString(FlexLoanCal[selectedRow, 1]);
                                TxtYear.Text = Convert.ToString(FlexLoanCal[selectedRow, 2]);
                                CmbType.Text = Convert.ToString(FlexLoanCal[selectedRow, 3]);
                                TxtEmpName.Text = Convert.ToString(FlexLoanCal[selectedRow, 4]);
                                if (TxtEmpName.Text != "")
                                {
                                    TxtempCode.Text = SW.SWGetTblFld("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", TxtEmpName.Text, "", "", "", "");
                                }
                                else
                                {
                                    TxtempCode.Text = "";

                                    TxtEmployeeCode.Text = SW.SWGetTblFld("PreparedBy", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                                    //CmbType.Text = SW.SWGetTblFld("Type", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                                }
                                if (Convert.ToString(FlexLoanCal[selectedRow, 3]) == "SALARY EMI")
                                {
                                    TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                                    txtLoanNo.Text = "";
                                }
                                else
                                {
                                    TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LoanNo", Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]));
                                    txtLoanNo.Text = Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]);
                                }
                                TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                                DisplayDtTable(CmbMonth.Text, TxtYear.Text, "Select", CmbType.Text, txtLoanNo.Text);
                                TpLoanCalculation.SelectedTab = Add;
                                GrdLoanCalculation.Focus();
                                SW.SWFormButtonStatus(this, "Update");

                                if (StrAction == "Update")
                                {
                                    BtnSubmit.Enabled = false;
                                }
                                CmbMonth.Enabled = false;
                                CmbType.Enabled = false;
                            }
                            else if (FlexLoanCal.ColSel == 6)
                            {
                                //FrmLoanCalculation_Activated("", e);
                                SW.SetFunctionalrights("HR", "Loan Calculation");
                                //if (MdlAuto.StrDelete == "0")
                                //{
                                //    MessageBox.Show("Delete not allowed", CompanyName);
                                //    return;
                                //}
                                //MessageBox.Show("Delete not allowed for processed Salary data");
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                                    DeleteDtData = BL.SelectLoanCalculation(Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 1]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 2]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 3]), Convert.ToString(FlexLoanCal[FlexLoanCal.Row, 7]), "Delete");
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
                                    CmbType.Enabled = true;
                                    CmbMonth.Enabled = true;

                                }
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

        
    }

}
