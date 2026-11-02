using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class FrmSalayProcessApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmSalayProcessApproval()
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
            int FirstLevelFlag = 0;
            int SecondLevelFlag = 0;
            int ThirdLevelFlag = 0;
            String FirstLevelApprovedName = "", SecondLevelApprovedName = "", ThirdLevelApprovedName = "";
            String FirstLevelApprovedDate = "", SecondLevelApprovedDate = "", ThirdLevelApprovedDate = "";
            String FirstLevelApprovalRemarks = "", SecondLevelApprovalRemarks = "", ThirdLevelApprovalRemarks = "";
            String Status = "";
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                if (CmbStatus.Text == "Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Not Approved";
                }
                SecondLevelFlag = 0;
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = MdlAuto.StrUserName;
                SecondLevelApprovedName = "";
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = txtRemark1.Text;
                SecondLevelApprovalRemarks = "";
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SecondLevelApprovedDate = "";
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                FirstLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Not Approved";
                }
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = SW.SWGetTblFldExa("FirstLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear",TxtYear.Text,"","");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFldExa("FirstLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFldExa("FirstLevelApprovedDate", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                SecondLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                FirstLevelFlag = 1;
                SecondLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Not Approved";
                }
                FirstLevelApprovedName = SW.SWGetTblFldExa("FirstLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                SecondLevelApprovedName = SW.SWGetTblFldExa("SecondLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "SecondLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFldExa("FirstLevelApprovedDate", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                SecondLevelApprovedDate = SW.SWGetTblFldExa("SecondLevelApprovedDate", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "SecondLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFldExa("FirstLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFldExa("SecondLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "SecondLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                ThirdLevelApprovalRemarks = "";
            }
            System.Data.DataTable dt = new System.Data.DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Category", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NoOfHolidays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("WorkedDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AbsentDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PaidHolidayCount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("BASIC", typeof(Double)));
            DtData.Columns.Add(new DataColumn("HRA", typeof(Double)));
            DtData.Columns.Add(new DataColumn("MedicalAllowance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ConveyanceAllowance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SpecialAllowance", typeof(Double)));
            DtData.Columns.Add(new DataColumn("OTWages", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TotalEarning", typeof(Double)));
            DtData.Columns.Add(new DataColumn("LOP", typeof(Double)));
            DtData.Columns.Add(new DataColumn("LoanOrAdvanceDeduction", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PF", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ProfessionalTax", typeof(Double)));
            DtData.Columns.Add(new DataColumn("IncomeTax", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TotalDeduction", typeof(Double)));
            DtData.Columns.Add(new DataColumn("GrossAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Status", typeof(String)));
            DtData.Columns.Add(new DataColumn("FirstLevelApprovalFlag", typeof(int)));
            DtData.Columns.Add(new DataColumn("FirstLevelApprovedBy", typeof(String)));
            DtData.Columns.Add(new DataColumn("FirstLevelApprovedDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("FirstLevelApprovalRemarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SecondLevelApprovalFlag", typeof(int)));
            DtData.Columns.Add(new DataColumn("SecondLevelApprovedBy", typeof(String)));
            DtData.Columns.Add(new DataColumn("SecondLevelApprovedDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SecondLevelApprovalRemarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("ThirdLevelApprovalFlag", typeof(int)));
            DtData.Columns.Add(new DataColumn("ThirdLevelApprovedBy", typeof(String)));
            DtData.Columns.Add(new DataColumn("ThirdLevelApprovedDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ThirdLevelApprovalRemarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remark", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("CreatedDate", typeof(String)));

            int MonthNo = CmbMonth.SelectedIndex + 1;
            String CreatedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdSalaryProcess.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GrdSalaryProcess.Rows[i].Cells[21].Value) == false)
                {
                    DRow = DtData.NewRow();
                    DRow["Category"] = Convert.ToString(CmbCategory.Text);
                    DRow["PMonth"] = Convert.ToString(CmbMonth.Text);
                    DRow["MonthNo"] = MonthNo;
                    DRow["PYear"] = Convert.ToString(TxtYear.Text);
                    DRow["EmployeeCode"] = Convert.ToString(GrdSalaryProcess.Rows[i].Cells[0].Value);
                    DRow["TotalDays"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[2].Value);
                    DRow["NoOfHolidays"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[3].Value);
                    DRow["WorkedDays"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[4].Value);
                    DRow["AbsentDays"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[5].Value);
                    DRow["PaidHolidayCount"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[6].Value);
                    DRow["BASIC"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[7].Value);
                    DRow["HRA"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[8].Value);
                    DRow["MedicalAllowance"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[9].Value);
                    DRow["ConveyanceAllowance"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[10].Value);
                    DRow["SpecialAllowance"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[11].Value);
                    DRow["OTWages"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[12].Value);
                    DRow["TotalEarning"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[13].Value);
                    DRow["LOP"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[14].Value);
                    DRow["LoanOrAdvanceDeduction"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[15].Value);
                    DRow["PF"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[16].Value);
                    DRow["ProfessionalTax"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[17].Value);
                    DRow["IncomeTax"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[18].Value);
                    DRow["TotalDeduction"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[19].Value);
                    DRow["GrossAmount"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[13].Value);
                    DRow["NetAmount"] = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[20].Value);
                    DRow["Status"] = Status;
                    DRow["FirstLevelApprovalFlag"] = FirstLevelFlag;
                    DRow["FirstLevelApprovedBy"] = FirstLevelApprovedName;
                    DRow["FirstLevelApprovedDate"] = FirstLevelApprovedDate;
                    DRow["FirstLevelApprovalRemarks"] = FirstLevelApprovalRemarks;
                    DRow["SecondLevelApprovalFlag"] = SecondLevelFlag;
                    DRow["SecondLevelApprovedBy"] = SecondLevelApprovedName;
                    DRow["SecondLevelApprovedDate"] = SecondLevelApprovedDate;
                    DRow["SecondLevelApprovalRemarks"] = SecondLevelApprovalRemarks;
                    DRow["ThirdLevelApprovalFlag"] = ThirdLevelFlag;
                    DRow["ThirdLevelApprovedBy"] = ThirdLevelApprovedName;
                    DRow["ThirdLevelApprovedDate"] = ThirdLevelApprovedDate;
                    DRow["ThirdLevelApprovalRemarks"] = ThirdLevelApprovalRemarks;
                    DRow["Remark"] = txtRemark.Text;
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["CreatedDate"] = CreatedDate;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            dt = BL.SalaryProcessApproval(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, FirstLevelFlag.ToString(), SecondLevelFlag.ToString(), ThirdLevelFlag.ToString(), Status, Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdSalaryProcess.Rows.Clear();
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                //CmbMonth.Enabled = true;
                //CmbCategory.Enabled = true;
                this.Close();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TbCtrlSalaryProcess_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSalaryProcess.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    //SW.SWCntrlsClear(this);
                    //CmbMonth.SelectedIndex = -1;
                    //CmbSMonth.SelectedIndex = -1;
                    //GrdSalaryProcess.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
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
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void FrmSalayProcessApproval_FormClosing(object sender, FormClosingEventArgs e)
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
                //FrmApprovalList ApprovalList = new FrmApprovalList();
                //ApprovalList.ShowDialog();
                //ApprovalList.BringToFront();
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSalayProcessApproval_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSalayProcessApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSalaryProcess);
                SW.SWRowHeaderNo(GrdSalaryProcess);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ShowCurrentMonthYear();

                int DefaultWidth = 1004, CurrentWidth1 = 0, CurrentWidth2 = 0, WidthDiff1 = 0, WidthDiff2 = 0;
                CurrentWidth1 = this.GrpBox1.Width;
                CurrentWidth2 = this.GrpBox3.Width;
                WidthDiff1 = CurrentWidth1 - DefaultWidth;
                WidthDiff2 = CurrentWidth2 - DefaultWidth;

                GetAllControls(this.GrpBox1, WidthDiff1);
                GetAllControls(this.GrpBox3, WidthDiff2);
                FillApproval();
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
        private void FillApproval()
        {
            //MdlAuto.StrApprovalStage = "3rd Level";
            //MdlAuto.StrMonth="JUN";
            //MdlAuto.StrYear = "2013";
            //MdlAuto.StrCategory = "Employee";
            CmbMonth.Text = MdlAuto.StrMonth;
            TxtYear.Text = MdlAuto.StrYear;
            CmbCategory.Text = MdlAuto.StrCategory;
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                txtRemark1.Focus();
                txtApproved1.Text = EmployeeName;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved2.Visible = false;
                LblApprovedBy2.Visible = false;
                txtRemark2.Visible = false;
                LblRemarksReson2.Visible = false;
                txtRemark3.Visible = false;
                LblApprovedBy3.Visible = false;
                DisplayDtTable(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "Select");
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                txtRemark2.Focus();
                txtApproved2.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark3.Visible = false;
                LblApprovedBy3.Visible = false;
                String Approved1 = SW.SWGetTblFldExa("FirstLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFldExa("FirstLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                DisplayDtTable1(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "Select2nd");
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                txtApproved3.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark.Visible = true;
                LblRemark3.Visible = true;
                txtApproved3.Visible = true;
                LblApprovedBy3.Visible = true;
                txtRemark3.Visible = true;
                LblRemarksReson3.Visible = true;
                String Approved1 = SW.SWGetTblFldExa("FirstLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFldExa("FirstLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "FirstLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                String Approved2 = SW.SWGetTblFldExa("SecondLevelApprovedBy", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "SecondLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved2.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFldExa("SecondLevelApprovalRemarks", "Tbl_SalaryProcessApproval", "Category", CmbCategory.Text, "SecondLevelApprovalFlag", "1", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "", "");
                DisplayDtTable1(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "Select3rd");
            }
        }
        public void DisplayDtTable(String Category, String Month, String Year, String Type)
        {
            GrdSalaryProcess.Rows.Clear();
            System.Data.DataTable SelectDtData = new System.Data.DataTable();
            SelectDtData = BL.SelectSalaryProcess(Category, Month, Year, Type,"","");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdSalaryProcess.Rows.Add();
                    GrdSalaryProcess.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    GrdSalaryProcess.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["TotalDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["NoOfHolidays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["WorkedDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["ApsentDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["PaidHolidayCount"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["BASIC"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["HRA"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["MedicalAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["ConveyanceAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["SpecialAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[12].Value = SelectDtData.Rows[i]["OTWages"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[13].Value = SelectDtData.Rows[i]["TotalEarning"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[14].Value = SelectDtData.Rows[i]["LOP"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[15].Value = SelectDtData.Rows[i]["LoanOrAdvanceDeduction"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[16].Value = SelectDtData.Rows[i]["PF"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[17].Value = SelectDtData.Rows[i]["ProfessionalTax"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[18].Value = SelectDtData.Rows[i]["IncomeTax"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[19].Value = SelectDtData.Rows[i]["TotalDeduction"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[20].Value = SelectDtData.Rows[i]["NetAmount"].ToString();
                }
            }
        }
        public void DisplayDtTable1(String Category, String Month, String Year, String Type)
        {
            GrdSalaryProcess.Rows.Clear();
            System.Data.DataTable SelectDtData = new System.Data.DataTable();
            SelectDtData = BL.SelectSalaryProcessApproval(Category, Month, Year,1, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdSalaryProcess.Rows.Add();
                    GrdSalaryProcess.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    GrdSalaryProcess.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["TotalDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["NoOfHolidays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["WorkedDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["AbsentDays"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["PaidHolidayCount"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["BASIC"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["HRA"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["MedicalAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["ConveyanceAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["SpecialAllowance"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[12].Value = SelectDtData.Rows[i]["OTWages"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[13].Value = SelectDtData.Rows[i]["TotalEarning"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[14].Value = SelectDtData.Rows[i]["LOP"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[15].Value = SelectDtData.Rows[i]["LoanOrAdvanceDeduction"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[16].Value = SelectDtData.Rows[i]["PF"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[17].Value = SelectDtData.Rows[i]["ProfessionalTax"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[18].Value = SelectDtData.Rows[i]["IncomeTax"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[19].Value = SelectDtData.Rows[i]["TotalDeduction"].ToString();
                    GrdSalaryProcess.Rows[i].Cells[20].Value = SelectDtData.Rows[i]["NetAmount"].ToString();
                }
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
        private void CalculateTotal()
        {
            Double BASIC = 0.00, TotalBASIC = 0.00, HRA = 0.00, TotalHRA = 0.00, MA = 0.00, TotalMA = 0.00, CA = 0.00, TotalCA = 0.00,
                SA = 0.00, TotalSA = 0.00, OT = 0.00, TotalOT = 0.00, Earnings = 0.00, TotalEarnings = 0.00, LOP = 0.00, TotalLOP = 0.00,
                Loan = 0.00, TotalLoan = 0.00, PF = 0.00, TotalPF = 0.00, PT = 0.00, TotalPT = 0.00, IncomeTax = 0.00, TotalIncomeTax = 0.00,
                Deduction = 0.00, TotalDeduction = 0.00, NetAmount = 0.00, TotalNetAmount = 0.00, HoldAmount = 0.00, TotalHoldAmount = 0.00;

            for (int i = 0; i < GrdSalaryProcess.Rows.Count; i++)
            {
                if (Convert.ToBoolean(GrdSalaryProcess.Rows[i].Cells[21].Value) == false)
                {
                    BASIC = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[7].Value);
                    HRA = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[8].Value);
                    MA = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[9].Value);
                    CA = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[10].Value);
                    SA = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[11].Value);
                    OT = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[12].Value);
                    Earnings = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[13].Value);
                    LOP = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[14].Value);
                    Loan = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[15].Value);
                    PF = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[16].Value);
                    PT = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[17].Value);
                    IncomeTax = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[18].Value);
                    Deduction = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[19].Value);
                    NetAmount = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[20].Value);

                    TotalBASIC = TotalBASIC + BASIC;
                    TotalHRA = TotalHRA + HRA;
                    TotalMA = TotalMA + MA;
                    TotalCA = TotalCA + CA;
                    TotalSA = TotalSA + SA;
                    TotalOT = TotalOT + OT;
                    TotalEarnings = TotalEarnings + Earnings;
                    TotalLOP = TotalLOP + LOP;
                    TotalLoan = TotalLoan + Loan;
                    TotalPF = TotalPF + PF;
                    TotalPT = TotalPT + PT;
                    TotalIncomeTax = TotalIncomeTax + IncomeTax;
                    TotalDeduction = TotalDeduction + Deduction;
                    TotalNetAmount = TotalNetAmount + NetAmount;
                }
                else
                {
                    HoldAmount = Convert.ToDouble(GrdSalaryProcess.Rows[i].Cells[20].Value);
                    TotalHoldAmount = TotalHoldAmount + HoldAmount;
                }
                TxtBASIC.Text = TotalBASIC.ToString();
                TxtHRA.Text = TotalHRA.ToString();
                TxtMA.Text = TotalMA.ToString();
                TxtCA.Text = TotalCA.ToString();
                TxtSA.Text = TotalSA.ToString();
                TxtOT.Text = TotalOT.ToString();
                TxtEarnings.Text = TotalEarnings.ToString();
                TxtLOP.Text = TotalLOP.ToString();
                TxtLoan.Text = TotalLoan.ToString();
                TxtPF.Text = TotalPF.ToString();
                TxtPT.Text = TotalPT.ToString();
                TxtIncomeTax.Text = TotalIncomeTax.ToString();
                TxtDeduction.Text = TotalDeduction.ToString();
                TxtNetAmount.Text = TotalNetAmount.ToString();
                TxtHoldAmount.Text = TotalHoldAmount.ToString();
            }
        }
        private void BtnApproved_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Save";
                CmbStatus.Text = "Approved";
                 if (SW.ValidateForm(this))
                {
                    ChangeRecord(StrAction);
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
                StrAction = "Save";
                CmbStatus.Text = "Not-Approved";
               
                if (SW.ValidateForm(this))
                {
                    ChangeRecord(StrAction);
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
                    //SW.SWFormButtonStatus(this, StrAction);
                    //SW.SWCntrlsClear(this);
                    //CmbStatus.SelectedIndex = -1;
                    //GrdSalaryProcess.Rows.Clear();
                    //StrAction = "Save";
                    //CmbMonth.Enabled = true;
                    //CmbCategory.Enabled = true;
                    this.Close();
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