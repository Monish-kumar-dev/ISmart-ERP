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
    public partial class FrmOTAllocation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();
        int OTEstAllocBasedonDept = 0;
        public FrmOTAllocation()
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
                SW.SWGridColor(GrdSOTAllocation);
                SW.SWRowHeaderNo(GrdSOTAllocation);
                SW.SetFunctionalrights("HR", "OT Allocation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
                if (RoundOtstr == "1")
                {
                    CobDep.Visible = true;
                    LblDepart.Visible = true;
                    label1.Visible = true;
                }
                else
                {
                    CobDep.Visible = false;
                    LblDepart.Visible = false;
                    label1.Visible = false;
                }
                if (RoundOtstr == "0" || RoundOtstr == "")
                {
                    //FillGrid1();
                }
                //ShowCurrentMonthYear();
                //TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);

                //DataTable DT = BL.SelectOTAllocation(TxtTDate.Text, CobZone.Text, CobDep.Text, CobShift.Text, "DepartmentCode");
                //if (DT.Rows.Count > 0)
                //{
                //    //for(int i=0;i<DT.Rows.Count-1;i++)
                //    //{
                //    //    CobDep.Items.Add(DT.Rows[i][1].ToString());
                //    //}
                //    CobDep.DataSource = DT;
                //    CobDep.DisplayMember = "DepartmentName";
                //    CobDep.ValueMember = "DepartmentCode";
                //}


                //CmbMonth.Focus();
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
                    case "Employee":
                        SW.SWComSearch("Select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                case "Employee":
                    int RowCount = GrdLoanCalculation.RowCount;
                    if ((GrdLoanCalculation.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdLoanCalculation, FrmView.listvar, 0))
                        {
                            GrdLoanCalculation.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdLoanCalculation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            //GrdLoanCalculation.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This Employee Code Is Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdLoanCalculation, FrmView.listvar, 0))
                        {
                            GrdLoanCalculation.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdLoanCalculation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("This Employee Code Already Exist", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }



        private void SubTotal()
        {
            //DateTime Intime, OutTime;

            //double total = 0.00;
            //for (int i = 0; i < GrdLoanCalculation.RowCount - 1; i++)
            //{
            //    Intime = Convert.ToDateTime(GrdLoanCalculation.Rows[i].Cells[3].Value);
            //    string date = Convert.ToDateTime(GrdLoanCalculation.Rows[i].Cells[3].Value).ToString("HH:mm");
            //    OutTime = Convert.ToDateTime(GrdLoanCalculation.Rows[i].Cells[4].Value);
            //    string date1 = Convert.ToDateTime(GrdLoanCalculation.Rows[i].Cells[4].Value).ToString("HH:mm");

            //    // TimeSpan AllottedOT = (Intime - OutTime);
            //    TimeSpan ActulOT = OutTime.Subtract(Intime);

            //    GrdLoanCalculation.Rows[i].Cells[5].Value = Convert.ToString(ActulOT);
            //    //DateTime Intime = DateTime.ParseExact(GrdLoanCalculation.Rows[i].Cells[3].Value);
            //    //DateTime OutTime = DateTime.ParseExact(OutTime, "HH:mm", new DateTimeFormatInfo());
            //    //TimeSpan AllottedOT = Intime.Subtract(OutTime);

            //    double totalallotedhour = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[7].Value);
            //    total = total + totalallotedhour;
            //    TxtAllotedHrs.Text = total.ToString();

            //}            
        }


        //private void ShowCurrentMonthYear()
        //{
        //    String sMonth = DateTime.Now.ToString("MM");
        //    String sYear = DateTime.Now.Year.ToString();
        //    TxtYear.Text = sYear;
        //    switch (sMonth)
        //    {
        //        case "01":
        //            CmbMonth.SelectedIndex = 0;
        //            break;
        //        case "02":
        //            CmbMonth.SelectedIndex = 1;
        //            break;
        //        case "03":
        //            CmbMonth.SelectedIndex = 2;
        //            break;
        //        case "04":
        //            CmbMonth.SelectedIndex = 3;
        //            break;
        //        case "05":
        //            CmbMonth.SelectedIndex = 4;
        //            break;
        //        case "06":
        //            CmbMonth.SelectedIndex = 5;
        //            break;
        //        case "07":
        //            CmbMonth.SelectedIndex = 6;
        //            break;
        //        case "08":
        //            CmbMonth.SelectedIndex = 7;
        //            break;
        //        case "09":
        //            CmbMonth.SelectedIndex = 8;
        //            break;
        //        case "10":
        //            CmbMonth.SelectedIndex = 9;
        //            break;
        //        case "11":
        //            CmbMonth.SelectedIndex = 10;
        //            break;
        //        case "12":
        //            CmbMonth.SelectedIndex = 11;
        //            break;
        //    }
        //}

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
                SW.SetFunctionalrights("HR", "OT Allocation");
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

            //if (BtnSubmit.Text == "&Submit")
            //{
            //    string isAlreadyProcess = SW.SWGet_NameTwo("TDate", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"), "Department", CobDep.SelectedValue.ToString());
            //    if (!string.IsNullOrEmpty(isAlreadyProcess))
            //    {
            //        MessageBox.Show("Already Processed");
            //        return;
            //    }
            //}
            if (AlreadyExist() == false)
            {
                return;
            }

            System.Data.DataTable dt = new System.Data.DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Zone", typeof(String)));
            DtData.Columns.Add(new DataColumn("Department", typeof(String)));
            DtData.Columns.Add(new DataColumn("Shift", typeof(String)));
            DtData.Columns.Add(new DataColumn("StartTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("EndTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmpName", typeof(String)));
            DtData.Columns.Add(new DataColumn("EstimationHrs", typeof(String)));
            DtData.Columns.Add(new DataColumn("InTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("OutTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActulOT", typeof(String)));
            DtData.Columns.Add(new DataColumn("OTEstimate", typeof(String)));
            DtData.Columns.Add(new DataColumn("AllottedOT", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalallotedHrs", typeof(String)));


            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdLoanCalculation.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["TDate"] = Convert.ToString(C1FromDt.Text);
                DRow["Zone"] = Convert.ToString(CobZone.Text);
                DRow["Department"] = Convert.ToString(CobDep.SelectedValue);
                DRow["Shift"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[2].Value);
                DRow["StartTime"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[4].Value);
                DRow["EndTime"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[5].Value);
                DRow["EmpCode"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[0].Value);
                DRow["EmpName"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[1].Value);
                DRow["EstimationHrs"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[6].Value);
                DRow["InTime"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[7].Value);
                DRow["OutTime"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[8].Value);
                DRow["ActulOT"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[10].Value);
                DRow["AllottedOT"] = Convert.ToString(GrdLoanCalculation.Rows[i].Cells[11].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DRow["TotalallotedHrs"] = TxtAllotedHrs.Text;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
           // dt = BL.OTAllocation(C1FromDt.Text, CobZone.Text, CobDep.Text, CobShift.Text, TxtStart.Text, TxtEnd.Text, Type, DtAllocate);
            dt = BL.OTAllocation(C1FromDt.Text, CobZone.Text,Convert.ToString(CobDep.SelectedValue), CobShift.Text, TxtStart.Text, TxtEnd.Text, Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdLoanCalculation.Rows.Clear();
                SW.SetFunctionalrights("HR", "OT Allocation");
                StrAction = "Save";
                C1FromDt.Value = null;
                SW.SWFormButtonStatus(this, "Save");
                CobDep.DataSource = null;
                CobDep.SelectedIndex = -1;
                C1FromDt.Enabled = true;
                CobDep.Enabled = true;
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
                    if (AlreadyExist() == false)
                    {
                        return;
                    }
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
        private bool AlreadyExist()
        {
            bool Ex = true;
            if (CobDep.Text != "" && CobDep.Text != null && StrAction == "Save" )
            {
               
                string isAlreadyProcess = SW.SWGet_NameTwo("TDate", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"), "Department", CobDep.SelectedValue.ToString());
                if (!string.IsNullOrEmpty(isAlreadyProcess))
                {
                    MessageBox.Show("Already Processed");
                    Ex = false;
                }
               
            }
            return Ex;
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                dt.Rows.Clear();
                SW.SetFunctionalrights("HR", "OT Allocation");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GrdLoanCalculation.Rows.Clear();
                C1FromDt.Value = null;
                C1FromDt.Focus();
                CobDep.DataSource = null;
                CobDep.SelectedIndex = -1;
                C1FromDt.Enabled = true;
                CobDep.Enabled = true;
                // dateTimePicker1.ResetText();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (CmbMonth.Text != "")
        //        {
        //            if (StrAction == "Save")
        //            {
        //                //if (SW.ChkRepeatDataTwo("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
        //                //{
        //                //    MessageBox.Show("Already salary process done for this month", CompanyName);
        //                //    CmbMonth.SelectedIndex = -1;
        //                //    CmbMonth.Focus();
        //                //    return;
        //                //}
        //                //if (SW.ChkRepeatDataTwo("Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
        //                //{
        //                //    MessageBox.Show("Already process for this month", CompanyName);
        //                //    CmbMonth.SelectedIndex = -1;
        //                //    CmbMonth.Focus();
        //                //    return;
        //                //}
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtYear_Validated(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtYear.Text != "")
        //        {
        //            if (TxtYear.Text.Length == 4)
        //            {
        //                if (StrAction == "Save")
        //                {
        //                    //if (SW.ChkRepeatDataTwo("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
        //                    //{
        //                    //    MessageBox.Show("Already salary process done for this month", CompanyName);
        //                    //    CmbMonth.SelectedIndex = -1;
        //                    //    CmbMonth.Focus();
        //                    //    return;
        //                    //}
        //                    //if (SW.ChkRepeatDataTwo("Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text) == false)
        //                    //{
        //                    //    MessageBox.Show("Already process for this month", CompanyName);
        //                    //    CmbMonth.SelectedIndex = -1;
        //                    //    CmbMonth.Focus();
        //                    //    return;
        //                    //}
        //                }
        //            }
        //            else
        //            {
        //                MessageBox.Show("Enter Valid Year", CompanyName);
        //                TxtYear.Clear();
        //                TxtYear.Focus();
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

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

        //private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if (StrAction == "Save")
        //        {
        //            SW.NumbersOnly(TxtYear.Text, e);
        //        }
        //        else
        //        {
        //            e.Handled = true;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TpLoanCalculation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TabControlOTAllocation.SelectedTab.Text == "Edit")
                {
                    FillGrid("CurrentMonth");
                    //FillGrid();
                    //SW.SWCntrlsClear(this);
                    //CmbMonth.SelectedIndex = -1;
                    //CmbSMonth.SelectedIndex = -1;
                    //GrdLoanCalculation.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        //CmbMonth.Enabled = true;
                        //ShowCurrentMonthYear();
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

        //private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.NumbersOnly(TxtSYear.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void CmbSMonth_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (CmbSMonth.Text != "")
        //        {
        //            con = SW.SwotConnection();
        //            con.Open();
        //            String StrSql = "";
        //            if (TxtSYear.Text == "")
        //            {
        //                //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PMonth='" + CmbSMonth.Text + "'";
        //                dt = BL.SelectLoanCalculation("", "", CmbSMonth.Text, "", "SelectedIndexChanged1");
        //            }
        //            else
        //            {
        //                //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PMonth='" + CmbSMonth.Text + "' and PYear='" + TxtSYear.Text + "'";
        //                dt = BL.SelectLoanCalculation("", "", CmbSMonth.Text, TxtSYear.Text, "SelectedIndexChanged2");
        //            }
        //            cmd = new SqlCommand(StrSql, con);
        //            GrdSOTAllocation.Rows.Clear();
        //            if (dt.Rows.Count > 0)
        //            {
        //                for (int i = 0; i < dt.Rows.Count; i++)
        //                {
        //                    GrdSOTAllocation.Rows.Add();
        //                    GrdSOTAllocation.Rows[i].Cells[0].Value = dt.Rows[i]["PMonth"].ToString();
        //                    GrdSOTAllocation.Rows[i].Cells[1].Value = dt.Rows[i]["PYear"].ToString();
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtSYear_Validated(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtSYear.Text != "")
        //        {
        //            if (TxtSYear.Text.Length == 4)
        //            {
        //                con = SW.SwotConnection();
        //                con.Open();
        //                String StrSql = "";
        //                if (CmbSMonth.Text == "")
        //                {
        //                    //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PYear='" + TxtSYear.Text + "'";
        //                    dt = BL.SelectLoanCalculation("", "", "", TxtSYear.Text, "Validated1");
        //                }
        //                else
        //                {
        //                    //StrSql = "Select Distinct PMonth,PYear From Tbl_LoanCalculation Where PYear='" + TxtSYear.Text + "' and PMonth='" + CmbSMonth.Text + "'";
        //                    dt = BL.SelectLoanCalculation("", "", CmbSMonth.Text, TxtSYear.Text, "Validated2");
        //                }
        //                cmd = new SqlCommand(StrSql, con);
        //                GrdSOTAllocation.Rows.Clear();
        //                if (dt.Rows.Count > 0)
        //                {
        //                    for (int i = 0; i < dt.Rows.Count; i++)
        //                    {
        //                        GrdSOTAllocation.Rows.Add();
        //                        GrdSOTAllocation.Rows[i].Cells[0].Value = dt.Rows[i]["PMonth"].ToString();
        //                        GrdSOTAllocation.Rows[i].Cells[1].Value = dt.Rows[i]["PYear"].ToString();
        //                    }
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {

                FillGrid("All");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void FillGrid(string type)
        //{

        //    DataTable Dt = new DataTable();
        //    Dt = BL.SelectFormOT("FillGrid", MdlAuto.StrAccYear);
        //    FlxSOTAllocation.Rows.Count = 1;
        //    if (Dt.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < Dt.Rows.Count; i++)
        //        {
        //            FlxSOTAllocation.Rows.Add();
        //            FlxSOTAllocation[i + 1, 1] = Convert.ToDateTime(Dt.Rows[i]["OTDate"]).ToString("dd/MM/yyyy");
        //        }
        //        SW.SWRowHeaderNocomp(FlxSOTAllocation);
        //    }
        //}

        private void GrdSLoanCalculation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSOTAllocation.CurrentCell.ColumnIndex == 3)
                    {
                        FrmLoanCalculation_Activated("", e);
                        SW.SetFunctionalrights("HR", "OT Allocation");
                        StrAction = "Update";
                        //CmbMonth.Text = Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[0].Value);
                        //TxtYear.Text = Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[1].Value);
                        //TxtEmployeeCode.Text = SW.SWGetTblFld("PreparedBy", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                        //TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                        //TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                        DisplayTable(Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[2].Value), "", "Select");
                        TabControlOTAllocation.SelectedTab = Add;
                        GrdLoanCalculation.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        //CmbMonth.Enabled = false;
                    }
                    else if (GrdSOTAllocation.CurrentCell.ColumnIndex == 4)
                    {
                        FrmLoanCalculation_Activated("", e);
                        SW.SetFunctionalrights("HR", "OT Allocation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                            DeleteDtData = BL.SelectOTAllocation(Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[2].Value), "", "Delete");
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
                            FillGrid("CurrentMonth");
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

        private void GrdSLoanCalculation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSOTAllocation);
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
                SW.SWRowHeaderNo(GrdSOTAllocation);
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

        public void DisplayTable(String Date, String Zone, String Department, String Shift, String Type)
        {
            System.Data.DataTable SelectDtData = new System.Data.DataTable();
            System.Data.DataTable SelectDtData1 = new System.Data.DataTable();
           
            Date = Convert.ToDateTime(FlxSOTAllocation[FlxSOTAllocation.Row, 1]).ToString("dd/MM/yyyy");
            Department = Convert.ToString(FlxSOTAllocation[FlxSOTAllocation.Row, 3]);
            
            //Date = Convert.ToDateTime(FlxSOTAllocation.CurrentRow.Cells[0].Value).ToString("dd/MM/yyyy");
            //Department = Convert.ToString(FlxSOTAllocation.CurrentRow.Cells[2].Value);
            SelectDtData = BL.SelectOTAllocation(Date, "", Department, "", "Select");

            SelectDtData1 = BL.SelectOTAllocation(Date, "", Department, "", "ALLDepartmentCode");
            if (SelectDtData.Rows.Count > 0)
            {
                CobDep.DataSource = SelectDtData1;
                CobDep.ValueMember = "DepartmentCode";
                CobDep.DisplayMember = "DepartmentName";

                string Datet = Convert.ToDateTime(SelectDtData.Rows[0]["TDate"]).ToString("dd/MM/yyyy");
                C1FromDt.Value = Datet;
                CobZone.Text = SelectDtData.Rows[0]["Zone"].ToString();
                CobDep.Text = Department;
                CobShift.Text = SelectDtData.Rows[0]["Shift"].ToString();
                TxtStart.Text = SelectDtData.Rows[0]["ShiftStartTime"].ToString();
                TxtEnd.Text = SelectDtData.Rows[0]["ShiftEndTime"].ToString();
                TxtAllotedHrs.Text = SelectDtData.Rows[0]["TotalallotedHrs"].ToString();
                GrdLoanCalculation.Rows.Clear();
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdLoanCalculation.Rows.Add();
                    GrdLoanCalculation.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmpCode"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmpName"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["Shift"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["ShiftName"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["ShiftStartTime"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["ShiftEndTime"].ToString();

                    GrdLoanCalculation.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["EstimationHrs"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["InTime"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["OutTime"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["WorkingHours"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["ActulOT"].ToString();
                    GrdLoanCalculation.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["AllottedOT"].ToString();
                }
            }
            C1FromDt.Enabled = false;
            CobDep.Enabled = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
            if (RoundOtstr != "0" && RoundOtstr != "" && RoundOtstr!= null )
            {
                if (C1FromDt.Text == "")
                {
                    MessageBox.Show("Date should not be empty");
                    return;
                }
                if (ChkReverseData1("This Item ", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"), "", "", "") == false)
                {
                    if (CobDep.Text != "")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            string isAlreadyProcess = SW.SWGet_NameTwo("TDate", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"), "Department", CobDep.SelectedValue.ToString());
                            if (!string.IsNullOrEmpty(isAlreadyProcess))
                            {
                                MessageBox.Show("Already Processed");
                                return;
                            }
                        }
                        DataTable DT = BL.SelectOTAllocation(C1FromDt.Text, CobZone.Text, CobDep.SelectedValue.ToString(), CobShift.Text, "ShiftDepartment");
                        GrdLoanCalculation.Rows.Clear();
                        if (DT.Rows.Count > 0)
                        {
                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GrdLoanCalculation.Rows.Add();
                                GrdLoanCalculation.Rows[i].Cells[0].Value = DT.Rows[i]["EmployeeCode"].ToString();
                                GrdLoanCalculation.Rows[i].Cells[1].Value = DT.Rows[i]["EmployeeName"].ToString();
                                GrdLoanCalculation.Rows[i].Cells[2].Value = DT.Rows[i]["ShiftCode"].ToString();
                                GrdLoanCalculation.Rows[i].Cells[3].Value = DT.Rows[i]["ShiftName"].ToString();
                                GrdLoanCalculation.Rows[i].Cells[4].Value = Convert.ToDateTime(DT.Rows[i]["StartTime"]).ToString("HH:mm:ss");
                                GrdLoanCalculation.Rows[i].Cells[5].Value = Convert.ToDateTime(DT.Rows[i]["EndTime"]).ToString("HH:mm:ss");
                                GrdLoanCalculation.Rows[i].Cells[6].Value = Convert.ToDateTime(DT.Rows[i]["EstimationHrs"]).ToString("HH:mm:ss");
                                GrdLoanCalculation.Rows[i].Cells[7].Value = Convert.ToDateTime(DT.Rows[i]["FirstInTime"]).ToString("HH:mm:ss");
                                GrdLoanCalculation.Rows[i].Cells[8].Value = Convert.ToDateTime(DT.Rows[i]["LastOutTime"]).ToString("HH:mm:ss");
                                GrdLoanCalculation.Rows[i].Cells[9].Value = DT.Rows[i]["WorkingHours"];
                                GrdLoanCalculation.Rows[i].Cells[10].Value = DT.Rows[i]["OTHours"];
                                GrdLoanCalculation.Rows[i].Cells[11].Value = DT.Rows[i]["AllottedOT"];
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Attendance Date not Processed");
                    return;
                }
            }
            else if (RoundOtstr == "0" || RoundOtstr == "")
            {
                if (C1FromDt.Text == "")
                {
                    MessageBox.Show("Date should not be empty");
                    return;
                }
                if (ChkReverseData1("This Item ", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"), "", "", "") == false)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        string isAlreadyProcess = SW.SWGet_Name("TDate", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(C1FromDt.Text).ToString("yyyy-MM-dd"));
                        if (!string.IsNullOrEmpty(isAlreadyProcess))
                        {
                            MessageBox.Show("Already Processed");
                            return;
                        }
                    }

                    DataTable DT1 = BL.SelectOTAllocation(C1FromDt.Text, CobZone.Text, "", CobShift.Text, "Process");
                    GrdLoanCalculation.Rows.Clear();
                    if (DT1.Rows.Count > 0)
                    {
                        for (int i = 0; i < DT1.Rows.Count; i++)
                        {
                            GrdLoanCalculation.Rows.Add();
                            GrdLoanCalculation.Rows[i].Cells[0].Value = DT1.Rows[i]["EmployeeCode"].ToString();
                            GrdLoanCalculation.Rows[i].Cells[1].Value = DT1.Rows[i]["EmployeeName"].ToString();
                            GrdLoanCalculation.Rows[i].Cells[2].Value = DT1.Rows[i]["ShiftCode"].ToString();
                            GrdLoanCalculation.Rows[i].Cells[3].Value = DT1.Rows[i]["ShiftName"].ToString();
                            GrdLoanCalculation.Rows[i].Cells[4].Value = Convert.ToDateTime(DT1.Rows[i]["StartTime"]).ToString("HH:mm:ss");
                            GrdLoanCalculation.Rows[i].Cells[5].Value = Convert.ToDateTime(DT1.Rows[i]["EndTime"]).ToString("HH:mm:ss");
                            GrdLoanCalculation.Rows[i].Cells[6].Value = Convert.ToDateTime(DT1.Rows[i]["EstimationHrs"]).ToString("HH:mm:ss");
                            GrdLoanCalculation.Rows[i].Cells[7].Value = Convert.ToDateTime(DT1.Rows[i]["FirstInTime"]).ToString("HH:mm:ss");
                            GrdLoanCalculation.Rows[i].Cells[8].Value = Convert.ToDateTime(DT1.Rows[i]["LastOutTime"]).ToString("HH:mm:ss");
                            GrdLoanCalculation.Rows[i].Cells[9].Value = DT1.Rows[i]["WorkingHours"];
                            GrdLoanCalculation.Rows[i].Cells[10].Value = DT1.Rows[i]["OTHours"];
                            GrdLoanCalculation.Rows[i].Cells[11].Value = DT1.Rows[i]["AllottedOT"];
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Attendance Date not Processed");
                    return;
                }
            }
        }

        public bool ChkReverseData1(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
                // MessageBox.Show(Msg + " " + strData + " moved to " + Msg1, SWMsgTitle);
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }

        //private void TotalCalculation()
        //{
        //    Double TotCurrentMonthPay = 0.00;
        //    for (int i = 0; i < GrdLoanCalculation.Rows.Count; i++)
        //    {
        //        Double CurrentMonthPay = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[7].Value);
        //        Double Balance = Convert.ToDouble(GrdLoanCalculation.Rows[i].Cells[5].Value);
        //        GrdLoanCalculation.Rows[i].Cells[8].Value = Balance - CurrentMonthPay;
        //        TotCurrentMonthPay = TotCurrentMonthPay + CurrentMonthPay;
        //    }
        //    //TxtTotalLoan.Text = TotCurrentMonthPay.ToString();
        //}

        private void GrdLoanCalculation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                LblRowInsert.Visible = true;
                if (GrdLoanCalculation.CurrentCell.ColumnIndex == 0)
                {
                    LblHp1.Visible = true;
                }
                if (GrdLoanCalculation.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                // dateTimePicker1.CustomFormat = "dd/MM/yyyy";
                C1FromDt.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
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

        private void TxtTDate_TextChanged(object sender, EventArgs e)
        {
            if (C1FromDt.Text.Length == 10)
            {
                GrdLoanCalculation.Rows.Clear();
                DataTable DT = BL.SelectOTAllocation(C1FromDt.Text, "", "", "", "DepartmentCode");
                if (DT.Rows.Count > 0)
                {
                    CobDep.DataSource = DT;
                    CobDep.DisplayMember = "DepartmentName";
                    CobDep.ValueMember = "DepartmentCode";
                }
                else
                {
                    CobDep.DataSource = null;
                    CobDep.SelectedIndex = -1;
                }
            }
        }

        private void TxtSDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = true;
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    GrdSOTAllocation.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectOTAllocation(TxtSDate.Text, "", "", "", "Select");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSOTAllocation.Rows.Add();
                            GrdSOTAllocation.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["TDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSOTAllocation.Rows[i].Cells[0].Value = dt.Rows[i]["Zone"].ToString();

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

        private void TxtSDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSDate);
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

        private void TxtSDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text != "")
                {
                    GrdSOTAllocation.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectOTAllocation(TxtSDate.Text, "", "", "", "TextChange");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSOTAllocation.Rows.Add();
                            GrdSOTAllocation.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["TDate"]).ToString("dd/MM/yyyy");
                            GrdSOTAllocation.Rows[i].Cells[1].Value = dt.Rows[i]["Zone"].ToString();
                            GrdSOTAllocation.Rows[i].Cells[2].Value = dt.Rows[i]["Department"].ToString();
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

        private void CobZone_TextChanged(object sender, EventArgs e)
        {
            if (CobZone.Text != "")
            {
                CobDep.Items.Clear();
                CobDep.Text = "";
                //CobZone.Items.Clear();
                //CobZone.Text = "";
                CobShift.Items.Clear();
                CobShift.Text = "";
                GrdLoanCalculation.Rows.Clear();
                TxtStart.Text = "";
                TxtEnd.Text = "";
                //CobDep.Items.Remove(CobDep.Text);
                //CobZone.SelectedIndex = -1;
                //CobDep.SelectedValue = "";
                DataTable DT = BL.SelectOTAllocation(C1FromDt.Text, CobZone.Text, "", "", "ZoneDepartment");
                if (DT.Rows.Count > 0)
                {

                    GrdLoanCalculation.Rows.Clear();
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        //CobZone.Items.Add(DT.Rows[i]["Zone"].ToString());
                        CobDep.Items.Add(DT.Rows[i]["Department"].ToString());
                        //CobShift.Items.Add(DT.Rows[i]["Shift"].ToString());
                        //TxtStart.Text =DT.Rows[i]["ShiftStartTime"].ToString();
                        //TxtEnd.Text = DT.Rows[i]["ShiftEndTime"].ToString();
                        //GrdLoanCalculation.Rows.Add();
                        //GrdLoanCalculation.Rows[i].Cells[0].Value = DT.Rows[i]["EmployeeCode"].ToString();
                        //GrdLoanCalculation.Rows[i].Cells[1].Value = DT.Rows[i]["EmployeeName"].ToString();

                    }

                }
                //CobDep.Items.Clear();
                //CobZone.Items.Clear();
                //CobShift.Items.Clear();
            }
        }

        private void CobDep_TextChanged(object sender, EventArgs e)
        {

        }

        private void CobShift_TextChanged(object sender, EventArgs e)
        {

            if (CobShift.Text != "")
            {
                DataTable DT = BL.SelectOTAllocation(C1FromDt.Text, CobZone.Text, CobDep.Text, CobShift.Text, "ShiftTime");
                if (DT.Rows.Count > 0)
                {

                    GrdLoanCalculation.Rows.Clear();
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        //CobZone.Items.Add(DT.Rows[i]["Zone"].ToString());
                        //CobDep.Items.Add(DT.Rows[i]["Department"].ToString());
                        //CobShift.Items.Add(DT.Rows[i]["Shift"].ToString());
                        TxtStart.Text = DT.Rows[i]["ShiftStartTime"].ToString();
                        TxtEnd.Text = DT.Rows[i]["ShiftEndTime"].ToString();
                        GrdLoanCalculation.Rows.Add();
                        GrdLoanCalculation.Rows[i].Cells[0].Value = DT.Rows[i]["EmployeeCode"].ToString();
                        GrdLoanCalculation.Rows[i].Cells[1].Value = DT.Rows[i]["EmployeeName"].ToString();
                        GrdLoanCalculation.Rows[i].Cells[2].Value = DT.Rows[i]["EstimationHrs"].ToString();
                    }

                }
                //CobDep.Items.Clear();
                //CobZone.Items.Clear();
                //CobShift.Items.Clear();
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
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

        private void GrdLoanCalculation_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            LblRowInsert.Visible = false;
            LblHp1.Visible = false;
            SubTotal();

        }

        private void GrdLoanCalculation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLoanCalculation, 0, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdLoanCalculation.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Allocation");
                        FrmV.Show(this);
                    }
                    //else if (GrdService.CurrentCell.ColumnIndex == 3)
                    //{
                    //    Callsearch("CurrencyMaster");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                    //    FrmV.ShowDialog(this);
                    //}
                    //else
                    //{
                    //    e.SuppressKeyPress = false;
                    //}
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdLoanCalculation);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdLoanCalculation.Rows.Insert(GrdLoanCalculation.CurrentRow.Index, DataGrid);
                }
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

        private void GrdLoanCalculation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdLoanCalculation.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Allocation");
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

        private void CobZone_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void CobZone_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CobZone_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CobShift_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CobShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtStart_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtStart_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CobDep_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CobDep_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEnd_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEnd_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CobDep_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdLoanCalculation.Rows.Clear();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid("CurrentMonth");
        }

        private void C1FromDt_ValueChanged(object sender, EventArgs e)
        {
            if (C1FromDt.Text.Length == 10)
            {
                 string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
                 if (RoundOtstr != "0" && RoundOtstr != "" && RoundOtstr != null)
                 {
                     GrdLoanCalculation.Rows.Clear();
                     DataTable DT = BL.SelectOTAllocation(C1FromDt.Text, "", "", "", "DepartmentCode");
                     if (DT.Rows.Count > 0)
                     {
                         CobDep.DataSource = DT;
                         CobDep.DisplayMember = "DepartmentName";
                         CobDep.ValueMember = "DepartmentCode";
                     }
                     else
                     {
                         CobDep.DataSource = null;
                         CobDep.SelectedIndex = -1;
                     }
                 }
                 else
                 {
                     CobDep.DataSource = null;
                     CobDep.SelectedIndex = -1;
                 }
            }
        }

        private void C1FromDt_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.Delete;
            if ((int)e.KeyCode == keyCode)
            {
                C1FromDt.Value = null;
            }
        }

        //private void FillGrid()
        //{
        //    DataTable Dt = new DataTable();
        //    Dt = BL.SelectFormOT("FillGrid", MdlAuto.StrAccYear);
        //    FlxSOTAllocation.Rows.Count = 1;
        //    if (Dt.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < Dt.Rows.Count; i++)
        //        {
        //            FlxSOTAllocation.Rows.Add();
        //            FlxSOTAllocation[i + 1, 1] = Convert.ToDateTime(Dt.Rows[i]["OTDate"]).ToString("dd/MM/yyyy");
        //        }
        //        SW.SWRowHeaderNocomp(FlxSOTAllocation);
        //    }
        //}


        private void FillGrid(string type)
        {
            FlxSOTAllocation.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (type == "CurrentMonth")
            {
                dt = BL.SelectOTAllocation("", "", "", "", "CurrentMonth");
            }
            else
            {
                dt = BL.SelectOTAllocation("", "", "", "", "Fill");
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxSOTAllocation.Rows.Add();
                    FlxSOTAllocation[i + 1, 1] = Convert.ToDateTime(dt.Rows[i]["TDate"]).ToString("dd/MM/yyyy");
                    FlxSOTAllocation[i + 1, 2] = dt.Rows[i]["Zone"].ToString();
                    FlxSOTAllocation[i + 1, 3] = dt.Rows[i]["Department"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlxSOTAllocation);
            FlxSOTAllocation.ClearFilter(1);
            FlxSOTAllocation.ClearFilter(2);
            FlxSOTAllocation.ClearFilter(3);
        }

        private void FlxSOTAllocation_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int CurrentRow = FlxSOTAllocation.Row;
                int CurrentRow1 = FlxSOTAllocation.MouseRow;
                if (CurrentRow >= 1 && CurrentRow1 > 0)
                {
                    if (Convert.ToString(FlxSOTAllocation[CurrentRow, 1]) != "")
                    {
                        if (FlxSOTAllocation.ColSel == 4)
                        {
                            FrmLoanCalculation_Activated("", e);
                            SW.SetFunctionalrights("HR", "OT Allocation");
                            StrAction = "Update";
                            //CmbMonth.Text = Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[0].Value);
                            //TxtYear.Text = Convert.ToString(GrdSOTAllocation.CurrentRow.Cells[1].Value);
                            //TxtEmployeeCode.Text = SW.SWGetTblFld("PreparedBy", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                            //TxtTotalLoan.Text = SW.SWGetTblFld("TotalLoan", "Tbl_LoanCalculation", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                            //TxtPreparedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                            DisplayTable(Convert.ToString(FlxSOTAllocation[CurrentRow, 1]), "", Convert.ToString(FlxSOTAllocation[CurrentRow, 1]), "", "Select");
                            TabControlOTAllocation.SelectedTab = Add;
                            GrdLoanCalculation.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            //CmbMonth.Enabled = false;
                        }
                        if (FlxSOTAllocation.ColSel == 5)
                        {
                           // FrmLoanCalculation_Activated("", e);
                            SW.SetFunctionalrights("HR", "OT Allocation");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                                DeleteDtData = BL.SelectOTAllocation(Convert.ToString(FlxSOTAllocation[CurrentRow, 1]), "", Convert.ToString(FlxSOTAllocation[CurrentRow, 3]), "", "Delete");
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
                                FillGrid("CurrentMonth");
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

        private void FlxSOTAllocation_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlxSOTAllocation_Click(object sender, EventArgs e)
        {

        }

        private void C1FromDt_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void C1FromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, C1FromDt);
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
    }
}