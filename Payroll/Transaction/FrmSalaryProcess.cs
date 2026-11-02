using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms; 
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmSalayProcess : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();   
        String StrAction, StrErrorResult;
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        private int _checkboxCol = 33;

        public FrmSalayProcess()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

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
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        private void FrmSalayProcess_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
               // FlxGrdSalaryProcess.SetCellCheck(2, 2, 0);
                SW.SWGridColor(GrdSalaryEdit);
                SW.SWRowHeaderNo(GrdSalaryEdit);
                SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                SW.SetFunctionalrights("HR", "Salary Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                progressBar1.Visible = false;
                BtnSubmit.Text = "&Submit";
                ShowCurrentMonthYear();
                FillGrid();
                dt = BL.SalaryProcessLocation("", "Selectlocation");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbCategory.Items.Add(dt.Rows[i]["LocationCode"].ToString());
                }
                int DefaultWidth = 1004, CurrentWidth1 = 0, CurrentWidth2 = 0, WidthDiff1 = 0, WidthDiff2 = 0;
                CurrentWidth1 = this.GrpBox1.Width;
                CurrentWidth2 = this.GrpBox3.Width;
                WidthDiff1 = CurrentWidth1 - DefaultWidth;
                WidthDiff2 = CurrentWidth2 - DefaultWidth;

               // GetAllControls(this.GrpBox1, WidthDiff1);
                //GetAllControls(this.GrpBox2, WidthDiff1);
                //GetAllControls(this.GrpBox4, WidthDiff1);
                //GetAllControls(this.GrpBox3, WidthDiff2);
                CmbCategory.Focus();

                //Checkbox column
                Column checkboxCol = FlxGrdSalaryProcess.Cols[_checkboxCol];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Caption = "Hold";
                checkboxCol.Width = 75;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GetAllControls(Control container, int WidthDiff)
        {
            foreach (Control c in container.Controls)
            {
                GetAllControls(c, WidthDiff);
                if (c is System.Windows.Forms.TextBox || c is System.Windows.Forms.ComboBox || c is System.Windows.Forms.Label || c is System.Windows.Forms.Button || c is System.Windows.Forms.ProgressBar)
                {
                    System.Drawing.Point locationOnForm = c.Location;
                    c.Location = new System.Drawing.Point(locationOnForm.X + (WidthDiff / 2), locationOnForm.Y);
                }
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

        private void FrmSalayProcess_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSalayProcess_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Salary Process");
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
                //if (SW.ChkRepeatDataThree("Tbl_SalaryProcessCheck", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LocationCode", CmbCategory.Text) == false)
                //{
                //    MessageBox.Show("Already process for this month", CompanyName);
                //    return;
                //}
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
            DtData.Columns.Add(new DataColumn("EmpType", typeof(String)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NoOfHolidays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("WorkedDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ApsentDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PaidHolidayCount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SalaryPayDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EarningsAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthDays", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));

            DtData.Columns.Add(new DataColumn("HolidayAllowance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ShiftAllowance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PTAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("WelfareAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("HOLIDAYALLOWANCENEW", typeof(Double)));
            DtData.Columns.Add(new DataColumn("FoodDeduction", typeof(Double)));
            int MonthNo = CmbMonth.SelectedIndex + 1;
            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

            DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
            int ColCount = dt1.Rows.Count;

            DataTable SalaryOrder = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");

            progressBar1.Visible = true;
            progressBar1.Value = 0;
            progressBar1.Maximum = FlxGrdSalaryProcess.Rows.Count +1;
            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                progressBar1.Value = i;
                if (SalaryOrder.Rows.Count > 0)
                {
                    for (int count = 1; count <= SalaryOrder.Rows.Count; count++)
                    {
                        DRow = DtData.NewRow();
                        DRow["EmpType"] = Convert.ToString(CmbEmpType.Text);
                        DRow["LocationCode"] = Convert.ToString(CmbCategory.Text);
                        DRow["PMonth"] = Convert.ToString(CmbMonth.Text);
                        DRow["MonthNo"] = MonthNo;
                        DRow["PYear"] = Convert.ToString(TxtYear.Text);
                        DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalaryProcess[i, 1]);
                        //DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalaryProcess[i, 33]);
                        DRow["TotalDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 3]);
                        DRow["NoOfHolidays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 4]);
                        DRow["WorkedDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 5]);
                        DRow["ApsentDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 6]);
                       // DRow["PaidHolidayCount"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 7]);
                      DRow["SalaryPayDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 8]);

                        if (dt1.Rows.Count > 0)
                        {

                            for (int k = 1; k <= dt1.Rows.Count; k++)
                            {
                                if (Convert.ToString(SalaryOrder.Rows[count - 1]["ElementCode"]) == Convert.ToString(dt1.Rows[k - 1]["ElementCode"]))
                                {
                                    DRow["ActualAmount"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 9 + k - 1]);
                                    break;
                                }
                            }

                        }
                        DRow["ElementCode"] = SalaryOrder.Rows[count - 1]["ElementCode"].ToString();
                        DRow["EarningsAmount"] = Convert.ToDouble(FlxGrdSalaryProcess[i, ColCount + 9 + count - 1]);

                        DRow["Remarks"] = Convert.ToString(FlxGrdSalaryProcess[i, 9 + ColCount + SalaryOrder.Rows.Count]);
                        DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                        DRow["EntryDate"] = EntryDate;
                        DRow["MonthDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 9 + ColCount + SalaryOrder.Rows.Count + 1]);
                        DRow["RevNo"] = SW.SWGetMaxValue("Tbl_PayElementMapRev", "RevisionNo", Convert.ToString(FlxGrdSalaryProcess[i, 1]), "Employeecode", "", "");

                        //DRow["HolidayAllowance"] = Convert.ToDouble(FlxGrdSalaryProcess[i, ColCount + 29 + count - 1]);
                        //DRow["ShiftAllowance"] = Convert.ToDouble(FlxGrdSalaryProcess[i, ColCount + 30 + count - 1]);

                        //DRow["HolidayAllowance"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 10 + ColCount + SalaryOrder.Rows.Count + 1]);
                        //DRow["ShiftAllowance"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 11 + ColCount + SalaryOrder.Rows.Count + 1]);
                        //DRow["PTAmount"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 12 + ColCount + SalaryOrder.Rows.Count + 1]);
                        //DRow["WelfareAmt"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 10 + ColCount + SalaryOrder.Rows.Count + 1]);
                        DRow["HOLIDAYALLOWANCENEW"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 10 + ColCount + SalaryOrder.Rows.Count + 1]);
                        DRow["FoodDeduction"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 11 + ColCount + SalaryOrder.Rows.Count + 1]); 

                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }
            progressBar1.Value = 0;
            progressBar1.Maximum = 100;
            progressBar1.Value = 10;
            dt = BL.SalaryProcess(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, Type, DtAllocate, MdlAuto.StrAccYear,CmbEmpType.Text);
            progressBar1.Value = 50;
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
               // BL.SelectSalaryProcess("", CmbMonth.Text, TxtYear.Text, "", "1", "Payslip");
                progressBar1.Value = 100;
                progressBar1.Visible = false;
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                SW.SetFunctionalrights("HR", "Salary Process");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Enabled = true;
                CmbCategory.Enabled = true;
                CmbEmpType.SelectedIndex = -1;
                CmbMonth.Focus();
                CmbEmpType.Enabled = true;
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
                    //if (SW.ChkReverseDataThree("This Salary Process", "Tbl_SalaryProcessApproval", "PMonth", Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value), "PYear", Convert.ToString(GrdSalaryProcess.CurrentRow.Cells[2].Value), "Category", Convert.ToString(GrdSalaryProcess.CurrentRow.Cells[0].Value), "Approval") == false)
                    //{
                    //    return;
                    //}
                }
                //CalculateTotal();
                if (SW.ValidateForm(this))
                {
                    if (Convert.ToString(FlxGrdSalaryProcess[1, 1]) != "")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Code should not be empty", SW.strCompanyName);
                        FlxGrdSalaryProcess.Select(1, 1);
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
                    SW.SetFunctionalrights("HR", "Salary Process");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Rows.Count = 2;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbMonth.Enabled = true;
                    CmbCategory.Enabled = true;
                    CmbEmpType.Enabled = true;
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
                //if (CmbMonth.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        FlxGrdSalaryProcess.Rows.Count = 1;
                //        FlxGrdSalaryProcess.Rows.Count = 2;
                //        if (SW.ChkRepeatDataThree("Tbl_SalaryProcessCheck", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LocationCode", CmbCategory.Text) == false)
                //        {
                //            MessageBox.Show("Already process for this month", CompanyName);
                //            CmbMonth.SelectedIndex = -1;
                //            CmbMonth.Focus();
                //            return;
                //        }
                //    }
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {
                        //if (StrAction == "Save")
                        //{
                        //    if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text,"Category",CmbCategory.Text) == false)
                        //    {
                        //        MessageBox.Show("Already process for this month", CompanyName);
                        //        TxtYear.Clear();
                        //        TxtYear.Focus();
                        //        return;
                        //    }
                        //}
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

        private void TbCtrlSalaryProcess_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSalaryProcess.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CmbMonth.SelectedIndex = -1;
                    CmbSMonth.SelectedIndex = -1;
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Rows.Count = 2;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        CmbMonth.Enabled = true;
                        CmbCategory.Enabled = true;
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

        private void CmbSMonth_TextChanged(object sender, EventArgs e)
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
                        //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PMonth='" + CmbSMonth.Text + "'";
                        dt = BL.SelectSalaryProcess("", "","", CmbSMonth.Text, "","TextChanged1");
                    }
                    else
                    {
                        //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PMonth='" + CmbSMonth.Text + "' and PYear='" + TxtSYear.Text + "'";
                        dt = BL.SelectSalaryProcess("", "","", CmbSMonth.Text, TxtSYear.Text,"TextChanged2");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    GrdSalaryEdit.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSalaryEdit.Rows.Add();
                            GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                            GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                            GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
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
                            //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PYear='" + TxtSYear.Text + "'";
                            dt = BL.SelectSalaryProcess("", "", "","", TxtSYear.Text,"Validated1");
                        }
                        else
                        {
                            //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PYear='" + TxtSYear.Text + "' and PMonth='" + CmbSMonth.Text + "'";
                            dt = BL.SelectSalaryProcess("", "", "", CmbSMonth.Text, TxtSYear.Text,"Validated2");
                        }
                        cmd = new SqlCommand(StrSql, con);
                        GrdSalaryEdit.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdSalaryEdit.Rows.Add();
                                GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                                GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                                GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                CmbSMonth.SelectedIndex = -1;
                TxtSYear.Clear();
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
            GrdSalaryEdit.Rows.Clear();
            dt = BL.SelectSalaryProcess("", "", "", "", "", "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSalaryEdit.Rows.Add();
                    GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
                }
            }
        }

        private void GrdSSalaryProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSalaryEdit.CurrentCell.ColumnIndex == 4)
                    {
                        FrmSalayProcess_Activated("", e);
                        SW.SetFunctionalrights("HR", "Salary Process");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        CmbCategory.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value);
                        CmbMonth.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value);
                        TxtYear.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[2].Value);
                        CmbEmpType_Enter("", e);
                        CmbEmpType.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value);
                        DisplayDtTable(CmbCategory.Text, CmbMonth.Text, TxtYear.Text,"Select");
                        TbCtrlSalaryProcess.SelectedTab = Add;
                        FlxGrdSalaryProcess.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        CmbMonth.Enabled = false;
                        CmbCategory.Enabled = false;
                        CmbEmpType.Enabled = false;
                    }
                    else if (GrdSalaryEdit.CurrentCell.ColumnIndex == 5)
                    {
                        FrmSalayProcess_Activated("", e);
                        SW.SetFunctionalrights("HR", "Salary Process");
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        //if (SW.ChkReverseDataThree("This Salary Process", "Tbl_SalaryProcessApproval", "PMonth", Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value), "PYear", Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[2].Value), "Category", Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value), "Approval") == false)
                        //{
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                            DeleteDtData = BL.SelectSalaryProcess(Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[2].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "Delete");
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

        private void GrdSSalaryProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSalaryEdit);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSalaryProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSalaryEdit);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void SalaryProcess()
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    DataTable dt2 = BL.SelectSalaryProcess(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, CmbEmpType.Text, "", "Chkrepeat");

                    if (dt2.Rows.Count > 0)
                    {
                        if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                        {
                            MessageBox.Show("Already Processed", SW.strCompanyName);
                            return;
                        }
                    }

                    BtnProcess.Enabled = false;
                   
                     int colcount = 9;
                  // int colcount = 10;
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Cols.Frozen = 2;
                    progressBar1.Visible = true;
                    progressBar1.Value = 0;

                    DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                    colcount = colcount + dt1.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt1.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {

                            FlxGrdSalaryProcess[0, i + 9] = "Actual " + dt1.Rows[i]["Description"].ToString();
                           // FlxGrdSalaryProcess[0, i + 10] = "Actual " + dt1.Rows[i]["Description"].ToString();
                        }
                    }

                    dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                    colcount = colcount + dt.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            FlxGrdSalaryProcess[0, i + 9 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                           // FlxGrdSalaryProcess[0, i + 10 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                        }
                    }
             // FlxGrdSalaryProcess.Cols.Count = colcount + 2;
                //// FlxGrdSalaryProcess.Cols.Count = colcount + 3;
                 // FlxGrdSalaryProcess.Cols.Count = colcount + 5;
                  FlxGrdSalaryProcess.Cols.Count = colcount + 4;
                   // FlxGrdSalaryProcess.Cols.Count = colcount + 6;


                    FlxGrdSalaryProcess[0, colcount] = "Remarks";
                    FlxGrdSalaryProcess[0, colcount + 1] = "Month Days";

                   ////FlxGrdSalaryProcess[0, colcount + 2] = "HolidayAllowance";
                   ////FlxGrdSalaryProcess[0, colcount + 3] = "ShiftAllowance";
                   ////FlxGrdSalaryProcess[0, colcount + 4] = "PT Ammount";
                  //  FlxGrdSalaryProcess[0, colcount + 2] = "E-WELFARE";
                    FlxGrdSalaryProcess[0, colcount + 2] = "HI COUNT";
                    //FlxGrdSalaryProcess[0, colcount + 4] = "FOOD DEDUCTION";
                    FlxGrdSalaryProcess[0, colcount + 3] = "CANTEEN COUNT";

                    int MonthNo = CmbMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);
                    System.Data.DataSet DtDataSelect = new System.Data.DataSet();
                  
                    DtDataSelect = BL.SelectSalaryProcessDetCheck(MonthNo.ToString(), Year, MdlAuto.StrAccYear, CmbCategory.Text, CmbEmpType.Text);
                     

                    progressBar1.Maximum = DtDataSelect.Tables[1].Rows.Count;
                    
                    DataTable Found1 = new DataTable();
                    if (DtDataSelect.Tables[1].Rows.Count > 0)
                    {
                        for (int i = 1; i <= DtDataSelect.Tables[1].Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Rows.Add();
                            progressBar1.Value = i;
                            FlxGrdSalaryProcess[i, 1] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"].ToString();
                           // FlxGrdSalaryProcess[i, 33] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"].ToString();
 
                            //FlxGrdSalaryProcess[i, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"].ToString());
                            FlxGrdSalaryProcess[i, 2] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeName"].ToString();
                            FlxGrdSalaryProcess[i, 3] = DtDataSelect.Tables[1].Rows[i - 1]["TotalDays"];
                            FlxGrdSalaryProcess[i, 4] = DtDataSelect.Tables[1].Rows[i - 1]["NoOfHolidays"];
                            FlxGrdSalaryProcess[i, 5] = DtDataSelect.Tables[1].Rows[i - 1]["WorkedDays"];
                            FlxGrdSalaryProcess[i, 6] = DtDataSelect.Tables[1].Rows[i - 1]["AbsentDays"];
                            //FlxGrdSalaryProcess[i, 7] = DtDataSelect.Tables[1].Rows[i - 1]["PaidHolidayCount"];
                            FlxGrdSalaryProcess[i, 8] = DtDataSelect.Tables[1].Rows[i - 1]["SalaryPayDays"];
                         
                          //  FlxGrdSalaryProcess[i, 33] = DtDataSelect.Tables[1].Rows[i - 1]["TotalLeaveCount"].ToString(); 


                            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                            {
                                var Results1 = from row in DtDataSelect.Tables[2].AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("EarningsDescription") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9])))
                                               select row;
                                //var Results1 = from row in DtDataSelect.Tables[2].AsEnumerable()
                                //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 33])) && (row.Field<string>("EarningsDescription") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9])))
                                //               select row;

                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {

                                    FlxGrdSalaryProcess[i, count1 + 9] = Found1.Rows[0]["ActualAmount"];
                                   //FlxGrdSalaryProcess[i, count1 + 10] = Found1.Rows[0]["ActualAmount"];
                                }
                                else
                                {

                                    FlxGrdSalaryProcess[i, count1 + 9] = "0.00";
                                  //  FlxGrdSalaryProcess[i, count1 + 10] = "0.00";
                                }
                                Found1.Rows.Clear();
                            }



                            for (int count = 0; count < dt.Rows.Count; count++)
                            {
                                int Order = count + 1;
                                var Results1 = from row in DtDataSelect.Tables[0].AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("EarningsDescription") == Convert.ToString(FlxGrdSalaryProcess[0, count + 9 + dt1.Rows.Count])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];

                                   //FlxGrdSalaryProcess[i, count + 10 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                                }
                                else
                                {
                                    FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = 0;
                                    //FlxGrdSalaryProcess[i, count + 10 + dt1.Rows.Count] = 0;
                                }
                                Found1.Rows.Clear();
                            }


                            FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Tables[1].Rows[i - 1]["MonthDays"];
                          ////// FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Tables[0].Rows[i - 1]["TotalLeaveCount"];
                          //// FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Tables[3].Rows[i - 1]["TotalLeaveCount"];
                          //// FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Tables[4].Rows[i - 1]["shiftCodeCount"];
                          //// FlxGrdSalaryProcess[i, colcount + 4] = DtDataSelect.Tables[5].Rows[i - 1]["PTAmount"];

                           // FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Tables[6].Rows[i - 1]["Amount"];
                            FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Tables[6].Rows[i - 1]["HIAmount"];
                            FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Tables[7].Rows[i - 1]["FoodDeduction"];

                           //// FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"];
                           // FlxGrdSalaryProcess[i, colcount + 2] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"].ToString());

                        }
                        progressBar1.Visible = false;
                        FlxGrdSalaryProcess.AutoSizeCols();
                        //CalculateTotal();
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);



                        // progressBar1.Value = 200;
                        //DataTable Found1 = new DataTable();
                        //if (DtDataSelect.Rows.Count > 0)
                        //{
                        //    int j = 1;
                        //    for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                        //    {
                        //        j = j + 2;
                        //        FlxGrdSalaryProcess.Rows.Add();
                        //        progressBar1.Value = j + 200;
                        //        FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                        //        FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                        //        FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["TotalDays"];
                        //        FlxGrdSalaryProcess[i, 4] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                        //        FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                        //        FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                        //        FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                        //        FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];

                        //        for (int count = 0; count < dt.Rows.Count; count++)
                        //        {
                        //            int Order = count + 1;
                        //            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                        //            {
                        //                if (dt.Rows[count]["Description"].ToString() == dt1.Rows[count1]["Description"].ToString())
                        //                {
                        //                    var Results1 = from row in DtDataSelect.AsEnumerable()
                        //                                   where ((row.Field<string>("EarningsDescription" + Order) == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9]).Substring(7)) && (row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])))
                        //                                   select row;
                        //                    if (Results1.Any())
                        //                    {
                        //                        Found1 = Results1.CopyToDataTable();
                        //                    }
                        //                    if (Found1.Rows.Count > 0)
                        //                    {
                        //                        FlxGrdSalaryProcess[i, count1 + 9] = Found1.Rows[0]["ActualAmount" + Order];
                        //                    }
                        //                    else
                        //                    {
                        //                        FlxGrdSalaryProcess[i, count1 + 9] = "0.00";
                        //                    }
                        //                    Found1.Rows.Clear();
                        //                    break;
                        //                }
                        //            }
                        //        }

                        //        for (int count = 0; count < dt.Rows.Count; count++)
                        //        {
                        //            int Order = count + 1;
                        //            var Results1 = from row in DtDataSelect.AsEnumerable()
                        //                           where ((row.Field<string>("EarningsDescription" + Order) == Convert.ToString(FlxGrdSalaryProcess[0, count + 9 + dt1.Rows.Count])) && (row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])))
                        //                           select row;
                        //            if (Results1.Any())
                        //            {
                        //                Found1 = Results1.CopyToDataTable();
                        //            }
                        //            if (Found1.Rows.Count > 0)
                        //            {
                        //                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount" + Order];
                        //            }
                        //            else
                        //            {
                        //                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = 0;
                        //            }
                        //            Found1.Rows.Clear();
                        //        }


                        //        FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["MonthDays"];
                        //    }
                        //    // TotalCalculation();
                        //    progressBar1.Value = 1000;
                        //    progressBar1.Visible = false;
                        //    FlxGrdSalaryProcess.AutoSizeCols();
                        //    //CalculateTotal();
                        //    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        //}
                    }
                }
                BtnProcess.Enabled = true;
            }
            //catch (Exception)
            catch (Exception ex)
            {
                //BtnProcess.Enabled = true;
                //MessageBox.Show("Please Check Your Rule Engine", SW.strCompanyName);
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());



            }
        }
        private void  SalaryProcessthirtydays()
        {
             try
            {
                if (SW.ValidateForm(this))
                {
                    DataTable dt2 = BL.SelectSalaryProcess(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, CmbEmpType.Text, "", "Chkrepeat");

                    if (dt2.Rows.Count > 0)
                    {
                        if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                        {
                            MessageBox.Show("Already Processed", SW.strCompanyName);
                            return;
                        }
                    }

                    BtnProcess.Enabled = false;
                    int colcount = 9;
                    
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Cols.Frozen = 2;
                    progressBar1.Visible = true;
                    progressBar1.Value = 0;

                    DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                    colcount = colcount + dt1.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt1.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess[0, i + 9] = "Actual " + dt1.Rows[i]["Description"].ToString();
                        }
                    }

                    dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                    colcount = colcount + dt.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess[0, i + 9 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                        }
                    }
                    FlxGrdSalaryProcess.Cols.Count = colcount + 2;

                    FlxGrdSalaryProcess[0, colcount] = "Remarks";
                    FlxGrdSalaryProcess[0, colcount + 1] = "Month Days";


                    int MonthNo = CmbMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);
                    System.Data.DataSet DtDataSelect = new System.Data.DataSet();
                    DtDataSelect = BL.SelectSalaryProcessDetCheck30Days(MonthNo.ToString(), Year, MdlAuto.StrAccYear, CmbCategory.Text, CmbEmpType.Text);
                    progressBar1.Maximum = DtDataSelect.Tables[1].Rows.Count;
                    DataTable Found1 = new DataTable();
                    if (DtDataSelect.Tables[1].Rows.Count > 0)
                    {
                        for (int i = 1; i <= DtDataSelect.Tables[1].Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Rows.Add();
                            progressBar1.Value = i;
                            FlxGrdSalaryProcess[i, 1] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i, 2] = DtDataSelect.Tables[1].Rows[i - 1]["EmployeeName"].ToString();
                            FlxGrdSalaryProcess[i, 3] = DtDataSelect.Tables[1].Rows[i - 1]["TotalDays"];
                            FlxGrdSalaryProcess[i, 4] = DtDataSelect.Tables[1].Rows[i - 1]["NoOfHolidays"];
                            FlxGrdSalaryProcess[i, 5] = DtDataSelect.Tables[1].Rows[i - 1]["WorkedDays"];
                            FlxGrdSalaryProcess[i, 6] = DtDataSelect.Tables[1].Rows[i - 1]["AbsentDays"];
                            FlxGrdSalaryProcess[i, 7] = DtDataSelect.Tables[1].Rows[i - 1]["PaidHolidayCount"];
                            FlxGrdSalaryProcess[i, 8] = DtDataSelect.Tables[1].Rows[i - 1]["SalaryPayDays"];


                            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                            {
                                var Results1 = from row in DtDataSelect.Tables[2].AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("EarningsDescription") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[i, count1 + 9] = Found1.Rows[0]["ActualAmount"];
                                }
                                else
                                {
                                    FlxGrdSalaryProcess[i, count1 + 9] = "0.00";
                                }
                                Found1.Rows.Clear();
                            }



                            for (int count = 0; count < dt.Rows.Count; count++)
                            {
                                int Order = count + 1;
                                var Results1 = from row in DtDataSelect.Tables[0].AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("EarningsDescription") == Convert.ToString(FlxGrdSalaryProcess[0, count + 9 + dt1.Rows.Count])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                                }
                                else
                                {
                                    FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = 0;
                                }
                                Found1.Rows.Clear();
                            }


                            FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Tables[1].Rows[i - 1]["MonthDays"];
                        }
                        progressBar1.Visible = false;
                        FlxGrdSalaryProcess.AutoSizeCols();
                        //CalculateTotal();
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);



                        // progressBar1.Value = 200;
                        //DataTable Found1 = new DataTable();
                        //if (DtDataSelect.Rows.Count > 0)
                        //{
                        //    int j = 1;
                        //    for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                        //    {
                        //        j = j + 2;
                        //        FlxGrdSalaryProcess.Rows.Add();
                        //        progressBar1.Value = j + 200;
                        //        FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                        //        FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                        //        FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["TotalDays"];
                        //        FlxGrdSalaryProcess[i, 4] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                        //        FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                        //        FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                        //        FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                        //        FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];

                        //        for (int count = 0; count < dt.Rows.Count; count++)
                        //        {
                        //            int Order = count + 1;
                        //            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                        //            {
                        //                if (dt.Rows[count]["Description"].ToString() == dt1.Rows[count1]["Description"].ToString())
                        //                {
                        //                    var Results1 = from row in DtDataSelect.AsEnumerable()
                        //                                   where ((row.Field<string>("EarningsDescription" + Order) == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9]).Substring(7)) && (row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])))
                        //                                   select row;
                        //                    if (Results1.Any())
                        //                    {
                        //                        Found1 = Results1.CopyToDataTable();
                        //                    }
                        //                    if (Found1.Rows.Count > 0)
                        //                    {
                        //                        FlxGrdSalaryProcess[i, count1 + 9] = Found1.Rows[0]["ActualAmount" + Order];
                        //                    }
                        //                    else
                        //                    {
                        //                        FlxGrdSalaryProcess[i, count1 + 9] = "0.00";
                        //                    }
                        //                    Found1.Rows.Clear();
                        //                    break;
                        //                }
                        //            }
                        //        }

                        //        for (int count = 0; count < dt.Rows.Count; count++)
                        //        {
                        //            int Order = count + 1;
                        //            var Results1 = from row in DtDataSelect.AsEnumerable()
                        //                           where ((row.Field<string>("EarningsDescription" + Order) == Convert.ToString(FlxGrdSalaryProcess[0, count + 9 + dt1.Rows.Count])) && (row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])))
                        //                           select row;
                        //            if (Results1.Any())
                        //            {
                        //                Found1 = Results1.CopyToDataTable();
                        //            }
                        //            if (Found1.Rows.Count > 0)
                        //            {
                        //                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount" + Order];
                        //            }
                        //            else
                        //            {
                        //                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = 0;
                        //            }
                        //            Found1.Rows.Clear();
                        //        }


                        //        FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["MonthDays"];
                        //    }
                        //    // TotalCalculation();
                        //    progressBar1.Value = 1000;
                        //    progressBar1.Visible = false;
                        //    FlxGrdSalaryProcess.AutoSizeCols();
                        //    //CalculateTotal();
                        //    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        //}
                    }
                }
                BtnProcess.Enabled = true;
            }
            catch (Exception)
            {
                BtnProcess.Enabled = true;
                MessageBox.Show("Please Check Your Rule Engine", SW.strCompanyName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            String SalaryProcessA = "";
            SalaryProcessA = SW.SWGet_Name("Flag", "PayrollRules", "Flag", "31days");
            if (SalaryProcessA == "31days")
            {
                SalaryProcessthirtydays();
            }
            else
            {
                SalaryProcess();
               
            }

        }

        public void DisplayDtTable(String Category, String Month, String Year, String Type)
        {
            FlxGrdSalaryProcess.Rows.Count = 1;
            FlxGrdSalaryProcess.Cols.Frozen = 2;
            int colcount = 9;
               // int colcount = 10;
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Cols.Frozen = 2;
                progressBar1.Visible = true;
                progressBar1.Value = 0;
                progressBar1.Visible = true;
                progressBar1.Maximum = 10000;

                DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                colcount = colcount + dt1.Rows.Count;
                FlxGrdSalaryProcess.Cols.Count = colcount;
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        progressBar1.Value = i + 50;
                    

                        FlxGrdSalaryProcess[0, i + 9] = "Actual " + dt1.Rows[i]["Description"].ToString();
                       // FlxGrdSalaryProcess[0, i + 10] = "Actual " + dt1.Rows[i]["Description"].ToString();
                    }
                }

                dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                colcount = colcount + dt.Rows.Count;
                FlxGrdSalaryProcess.Cols.Count = colcount;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        progressBar1.Value = i + 50;

                        FlxGrdSalaryProcess[0, i + 9 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();

                        //FlxGrdSalaryProcess[0, i + 10 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                    }
                }
              // FlxGrdSalaryProcess.Cols.Count = colcount + 2;
               // FlxGrdSalaryProcess.Cols.Count = colcount + 6;
                FlxGrdSalaryProcess.Cols.Count = colcount + 4;
                FlxGrdSalaryProcess[0, colcount] = "Remarks";
                FlxGrdSalaryProcess[0, colcount + 1] = "Month Days";
               
              //  FlxGrdSalaryProcess[0, colcount + 2] = "EmpId";

                //FlxGrdSalaryProcess[0, colcount + 2] = "HolidayAllowance";
                //FlxGrdSalaryProcess[0, colcount + 3] = "ShiftAllowance";
                //FlxGrdSalaryProcess[0, colcount + 4] = "PT Ammount";
                //FlxGrdSalaryProcess[0, colcount + 5] = "E-WELFARE";

              //  FlxGrdSalaryProcess[0, colcount + 2] = "E-WELFARE";
               // FlxGrdSalaryProcess[0, colcount + 3] = "HOLIDAYALLOWANCE";
                FlxGrdSalaryProcess[0, colcount + 2] = "HI COUNT";
                FlxGrdSalaryProcess[0, colcount + 3] = "CANTEEN COUNT";

                progressBar1.Value = 100;
                System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                DtDataSelect = BL.SelectSalaryProcess(Category, Month, Year, Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "SelectDTCheck");

                System.Data.DataTable DtDataSelect1 = new System.Data.DataTable();
                DtDataSelect1 = BL.SelectSalaryProcess(Category, Month, Year, Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "SelectDTCheckSub");

                System.Data.DataTable DtDataSelect2 = new System.Data.DataTable();
                DtDataSelect2 = BL.SelectSalaryProcess(Category, Month, Year, Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "SelectDTCheckSubActual");

                progressBar1.Value = 200;
                DataTable Found1 = new DataTable();
                if (DtDataSelect.Rows.Count > 0)
                {
                    int j = 1;
                    for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                    {
                        j = j + 2;
                        FlxGrdSalaryProcess.Rows.Add();
                        progressBar1.Value = j + 200;
                       FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                      //  FlxGrdSalaryProcess[i, 33] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                     //   FlxGrdSalaryProcess[i, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString());
                          
                        FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                        FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["TotalDays"];
                        FlxGrdSalaryProcess[i, 4] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                        FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                        FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                       // FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                        FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];


                        for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                        {
                            var Results1 = from row in DtDataSelect2.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 9])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {

                                FlxGrdSalaryProcess[i, count1 + 9] = Found1.Rows[0]["ActualAmount"];
                               // FlxGrdSalaryProcess[i, count1 + 10] = Found1.Rows[0]["ActualAmount"];
                            }
                            else
                            {

                                FlxGrdSalaryProcess[i, count1 + 9] = "0.00";
                                //FlxGrdSalaryProcess[i, count1 + 10] = "0.00";
                            }
                            Found1.Rows.Clear();
                        }
                    


                        for (int count = 0; count < dt.Rows.Count; count++)
                        {
                            int Order = count + 1;
                            var Results1 = from row in DtDataSelect1.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 9 + dt1.Rows.Count])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {

                                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                                //FlxGrdSalaryProcess[i, count + 10 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                            }
                            else
                            {

                                FlxGrdSalaryProcess[i, count + 9 + dt1.Rows.Count] = 0;
                               // FlxGrdSalaryProcess[i, count + 10 + dt1.Rows.Count] = 0;
                            }
                            Found1.Rows.Clear();
                        }

                        FlxGrdSalaryProcess[i, colcount] = DtDataSelect.Rows[i - 1]["Remarks"];
                        FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["MonthDays"];

                        //FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["HolidayAllowance"];
                        //FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Rows[i - 1]["ShiftAllowance"];
                        //FlxGrdSalaryProcess[i, colcount + 4] = DtDataSelect.Rows[i - 1]["PTAmount"];
                        //FlxGrdSalaryProcess[i, colcount + 5] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
                       // FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
                        FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["HOLIDAYALLOWANCENEW"];
                        FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Rows[i - 1]["FoodDeduction"];
                    }
                    progressBar1.Value = 1000;
                    progressBar1.Visible = false;
                    FlxGrdSalaryProcess.AutoSizeCols();
                    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                }

            
            
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }           
        }


        private void TotalCalculation()
        {
            Double NetAmount = 0.00, TDS = 0.00;
            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 8])))
                {
                    FlxGrdSalaryProcess[i, 8] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 9])))
                {
                    FlxGrdSalaryProcess[i, 9] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 10])))
                {
                    FlxGrdSalaryProcess[i, 10] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 11])))
                {
                    FlxGrdSalaryProcess[i, 11] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 12])))
                {
                    FlxGrdSalaryProcess[i, 12] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 14])))
                {
                    FlxGrdSalaryProcess[i, 14] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 15])))
                {
                    FlxGrdSalaryProcess[i, 15] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 16])))
                {
                    FlxGrdSalaryProcess[i, 16] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 19])))
                {
                    FlxGrdSalaryProcess[i, 19] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 20])))
                {
                    FlxGrdSalaryProcess[i, 20] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 21])))
                {
                    FlxGrdSalaryProcess[i, 21] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 22])))
                {
                    FlxGrdSalaryProcess[i, 22] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 23])))
                {
                    FlxGrdSalaryProcess[i, 23] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 24])))
                {
                    FlxGrdSalaryProcess[i, 24] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 25])))
                {
                    FlxGrdSalaryProcess[i, 25] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 26])))
                {
                    FlxGrdSalaryProcess[i, 26] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 27])))
                {
                    FlxGrdSalaryProcess[i, 27] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 28])))
                {
                    FlxGrdSalaryProcess[i, 28] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 30])))
                {
                    FlxGrdSalaryProcess[i, 30] = 0;
                }
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdSalaryProcess[i, 31])))
                {
                    FlxGrdSalaryProcess[i, 31] = 0;
                }
                //NetAmount = Convert.ToDouble(FlxGrdSalaryProcess[i, 17]) - Convert.ToDouble(FlxGrdSalaryProcess[i, 26]);
                TDS = NetAmount- Convert.ToDouble(FlxGrdSalaryProcess[i, 25]);
                FlxGrdSalaryProcess[i, 27] = TDS;
                FlxGrdSalaryProcess[i, 28] = TDS.ToString("F0");    
               
            }

            FlxGrdSalaryProcess.Subtotal(AggregateEnum.Clear);
            for (int c = 9; c < FlxGrdSalaryProcess.Cols.Count - 6; c++)
            {
                if (c != 19)
                {
                    FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                }
                FlxGrdSalaryProcess.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
        }

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //if (CmbCategory.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        FlxGrdSalaryProcess.Rows.Count = 1;
                //        FlxGrdSalaryProcess.Rows.Count = 2;
                //        if (SW.ChkRepeatDataThree("Tbl_SalaryProcessCheck", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "LocationCode", CmbCategory.Text) == false)
                //        {
                //            MessageBox.Show("Already process for this month", CompanyName);
                //            CmbCategory.SelectedIndex = -1;
                //            CmbCategory.Focus();
                //            return;
                //        }
                //    }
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

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalayProcess_Activated(object sender, EventArgs e)
        {


        }

        private void FlxGrdSalaryProcess_EnterCell(object sender, EventArgs e)
        {
            try
            {
                //SubTotal();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdSalaryProcess_Validated(object sender, EventArgs e)
        {
            try
            {
                //TotalCalculation();
                //CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void FlxGrdSalaryProcess_AfterEdit(object sender, RowColEventArgs e)
        {
            try
            {
                //TotalCalculation();
                //CalculateTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }   
        }

        private void FlxGrdSalaryProcess_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdSalaryProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void CmbEmpType_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbEmpType.Items.Clear();
                cmd = new SqlCommand("select distinct TypeName from Tbl_EmployeeType", con);
                TheReader = cmd.ExecuteReader();
                CmbEmpType.Items.Clear();
                while (TheReader.Read())
                {
                    StrGradeName = TheReader["TypeName"].ToString();

                    if (StrGradeName != "" && StrGradeName != null)
                    {
                        CmbEmpType.Items.Add(StrGradeName);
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
                TheReader.Close();
                con.Close();
            }
        }

        private void GrpBox1_Enter(object sender, EventArgs e)
        {

        }

        private void Chk30Days_CheckedChanged(object sender, EventArgs e)
        {

        }

    }
}