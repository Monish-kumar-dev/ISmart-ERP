using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class SalaryProcessCumRpt : Form
    {
        SWOTCommon SW=new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        string StrAction = "";
        System.Data.DataTable DtDataSelect = new System.Data.DataTable();

        public SalaryProcessCumRpt()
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
                SqlDataReader TheReader;
                SqlConnection con;
                SqlCommand cmd;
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
        private void SalaryProcessCumRpt_Load(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.SalaryProcessLocation("", "Selectlocation");
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                CmbCategory.Items.Add(dt.Rows[i]["LocationCode"].ToString());
            }
            CmbPrint.SelectedIndex = 0;
            comboBox1.SelectedIndex = 0;
            if (MdlAuto.EmployeeReport == 1)
            {
                comboBox1.Enabled = false;
                TxtDeptCode.Enabled = false;
                TxtDeptName.Enabled = false;
                CmbEmpcat.Enabled = false;
                TxtContractCode.Enabled = false;
                
                TxtEmployeeCode.Enabled = false;
                TxtEmployeeName.Enabled = false;
                TxtBvCode.Enabled = false;
                TxtBussinessVerticalName.Enabled = false;
                //TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                //TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
             
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Department":
                    string Str = "Select distinct c.DepartmentCode,c.DepartmentName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_DepartmentMaster c  WHERE b.DepartmentCode=c.DepartmentCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbFromMonth.Text + "' and a.PYear='" + TxtYear.Text + "' ";
                    
                    if (TxtEmployeeCode.Text != "")
                    {
                        Str += "and a.EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    }
                    if (TxtContractCode.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + TxtContractCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    //if (TxtBvCode.Text != "")
                    //{
                    //    Str += "and b.BussinessDivisionCode='" + TxtBvCode.Text + "'";
                    //}
                    SW.SWComSearch(Str, "Department", "c.DepartmentCode", "c.DepartmentName", this, "WHERE", "Department Code", "Department Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ContractWorker":
                    Str = "Select distinct b.EmployeeCategory from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE  a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbFromMonth.Text + "' and a.PYear='" + TxtYear.Text + "' ";
                    if (TxtDeptCode.Text != "")
                    {
                        Str += "and b.DepartmentCode='" + TxtDeptCode.Text + "'";
                    }

                    if (TxtEmployeeCode.Text != "")
                    {
                        Str += "and a.EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    //if (TxtBvCode.Text != "")
                    //{
                    //    Str += "and b.BussinessDivisionCode='" + TxtBvCode.Text + "'";
                    //}
                    SW.SWComSearch(Str, "ContractWorker", "b.EmployeeCategory", "", this, "where", "", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EmployeeCode":
                    
                    Str = "Select distinct b.EmployeeCode,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and  a.PMonth in('"+CmbFromMonth.Text+"','"+CmbToMonth.Text +"')  and a.PYear='" + TxtYear.Text + "' ";
                    if (TxtDeptCode.Text != "")
                    {
                        Str += "and b.DepartmentCode='" + TxtDeptCode.Text + "'";
                    }

                    if (TxtContractCode.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + TxtContractCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    //if (TxtBvCode.Text != "")
                    //{
                    //    Str += "and b.BussinessDivisionCode='" + TxtBvCode.Text + "'";
                    //}
                    SW.SWComSearch(Str, "EmployeeCode", "b.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "BussinessVertical":
                    string stra2 = "select distinct b.BussinessDivCode,b.BussinessDivName  from tbl_SalaryProcessCheck a, Tbl_BussinessDivision b ,Tbl_EmployeeMaster c where a.EmployeeCode=b.EmployeeCode and a.EmployeeCode=c.EmployeeCode and a.PMonth='" + CmbFromMonth.Text + "' and a.PYear='" + TxtYear.Text + "' ";
                    if (TxtDeptCode.Text != "")
                    {
                        stra2 = stra2 + "and" + " " + "c.DepartmentCode=" + "'" + TxtDeptCode.Text + "'";
                    }
                    if (TxtContractCode.Text != "")
                    {
                        stra2 += "and b.EmployeeCategory='" + TxtContractCode.Text + "'";
                    }
                    if (TxtEmployeeCode.Text != "")
                    {
                        stra2 += "and a.EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        stra2 += "and c.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }

                    SW.SWComSearch(stra2, "BussinessVertical", "b.BussinessDivCode", "b.BussinessDivName", this, "where", "BussinessDivision Code", "BussinessDivision Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (comboBox1.Text == "")
                {
                    MessageBox.Show("Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);                    
                    comboBox1.Focus();
                    return;
                }
                if (CmbCategory.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        FlxGrdSalaryProcess.Rows.Count = 1;
                        if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbToMonth.Text, "PYear", TxtYear.Text, "Category", CmbCategory.Text) == false)
                        {
                            MessageBox.Show("Already process for this month", CompanyName);
                            CmbCategory.SelectedIndex = -1;
                            CmbCategory.Focus();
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Department":
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    break;

                case "ContractWorker":
                    TxtContractCode.Text = FrmView.listvar;
                  //  TxtContractName.Text = FrmView.ListSubVar1;
                    break;

                case "EmployeeCode":
                     TxtEmployeeCode.Text = FrmView.listvar;
                     TxtEmployeeName.Text = FrmView.ListSubVar;
                    break;

                case "BussinessVertical":
                    TxtBvCode.Text = FrmView.listvar;
                    TxtBussinessVerticalName.Text = FrmView.ListSubVar;
                    break;
            }
        }
       
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, FlxGrdSalaryProcess.Rows.Count, FlxGrdSalaryProcess.Cols.Count);
            if (comboBox1.Text == "Detailed")
            {
                TxtEmployeeCode.Tag = "S Employee Code";
            }
            else
            {
                TxtEmployeeCode.Tag = "";
            }

            if (SW.ValidateForm(this))
            {
                if (comboBox1.Text == "Detailed")
                {
                    DataTable dt = new DataTable();
                    int ToMonthNo = CmbToMonth.SelectedIndex + 1;
                    int FromMonthNo = CmbFromMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);
                    string FromYear = Convert.ToString(txtfromyear.Text);
          
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Cols.Count = 16;
                    FlxGrdSalaryProcess.Cols.Frozen = 3;
                    int colcount = 15;

                    FlxGrdSalaryProcess[0, 1] = "Swap Card No";
                    FlxGrdSalaryProcess[0, 2] = "Empolyee Code";
                    FlxGrdSalaryProcess[0, 3] = "Empolyee Name";
                    FlxGrdSalaryProcess[0, 4] = "Month";
                    FlxGrdSalaryProcess[0, 5] = "Date Of Join";
                    FlxGrdSalaryProcess[0, 6] = "Department";
                    FlxGrdSalaryProcess[0, 7] = "Designation";
                    FlxGrdSalaryProcess[0, 8] = "Month Days";
                    FlxGrdSalaryProcess[0, 9] = "Total Days";
                    FlxGrdSalaryProcess[0, 10] = "No Of Holiday";
                    FlxGrdSalaryProcess[0, 11] = "Worked Days";
                    FlxGrdSalaryProcess[0, 12] = "Absent Days";
                    FlxGrdSalaryProcess[0, 13] = "Paid Holiday Days";
                    FlxGrdSalaryProcess[0, 14] = "Salary Pay Days";
                   // FlxGrdSalaryProcess[0, 15] = "Bussiness Vertical";
                    FlxGrdSalaryProcess.Cols[1].Visible = false;

                    DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                    colcount = colcount + dt1.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt1.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess[0, i + 15] = "Actual " + dt1.Rows[i]["Description"].ToString();
                        }
                    }

                    dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                    colcount = colcount + dt.Rows.Count;
                    FlxGrdSalaryProcess.Cols.Count = colcount;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess[0, i + 15 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                        }
                    }
                    FlxGrdSalaryProcess.Cols.Count = colcount + 1;

                    FlxGrdSalaryProcess[0, colcount] = "Remarks";

                    System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                    DtDataSelect = BL.SelectSalaryProcessCumRpt(TxtDeptCode.Text, FromMonthNo.ToString(),txtfromyear.Text, ToMonthNo.ToString(), TxtYear.Text, TxtEmployeeCode.Text, "SelectDTCheck",TxtBvCode.Text,TxtContractCode.Text);

                    System.Data.DataTable DtDataSelect1 = new System.Data.DataTable();
                    DtDataSelect1 = BL.SelectSalaryProcessCumRpt(TxtDeptCode.Text, FromMonthNo.ToString(), txtfromyear.Text, ToMonthNo.ToString(), TxtYear.Text, TxtEmployeeCode.Text, "SelectDTCheckSub", TxtBvCode.Text, TxtContractCode.Text);

                    System.Data.DataTable DtDataSelect2 = new System.Data.DataTable();
                    DtDataSelect2 = BL.SelectSalaryProcessCumRpt(TxtDeptCode.Text, FromMonthNo.ToString(), txtfromyear.Text, ToMonthNo.ToString(), TxtYear.Text, TxtEmployeeCode.Text, "SelectDTCheckSubActual", TxtBvCode.Text, TxtContractCode.Text);

                    DataTable Found1 = new DataTable();
                    if (DtDataSelect.Rows.Count > 0)
                    {
                        int j = 1;
                        for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                        {
                            j = j + 2;
                            FlxGrdSalaryProcess.Rows.Add();
                            FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["SwapCardNo"].ToString();
                            FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                            FlxGrdSalaryProcess[i, 4] = DtDataSelect.Rows[i - 1]["PMonth"].ToString();
                            FlxGrdSalaryProcess[i, 5] = Convert.ToDateTime(DtDataSelect.Rows[i - 1]["DateOfJoin"]).ToString("dd/MM/yyyy");
                            FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["DepartmentName"].ToString();
                            FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["DesignationName"].ToString();
                            FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["MonthDays"];
                            FlxGrdSalaryProcess[i, 9] = DtDataSelect.Rows[i - 1]["TotalDays"];
                            FlxGrdSalaryProcess[i, 10] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                            FlxGrdSalaryProcess[i, 11] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                            FlxGrdSalaryProcess[i, 12] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                            FlxGrdSalaryProcess[i, 13] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                            FlxGrdSalaryProcess[i, 14] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];
                            //string BussinessDivisionCode = SW.SWGet_Name("BussinessDivName", "tbl_bussinessdivision", "BussinessDivCode", Convert.ToString(DtDataSelect.Rows[i - 1]["BussinessDivisionCode"]));
                            //FlxGrdSalaryProcess[i, 15] = BussinessDivisionCode;


                            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                            {
                                var Results1 = from row in DtDataSelect2.AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 16])) && (row.Field<string>("PMonth") == Convert.ToString(FlxGrdSalaryProcess[i, 4])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[i, count1 + 15] = Found1.Rows[0]["ActualAmount"];
                                }
                                else
                                {
                                    FlxGrdSalaryProcess[i, count1 + 15] = "0.00";
                                }
                                Found1.Rows.Clear();
                            }



                            for (int count = 0; count < dt.Rows.Count; count++)
                            {
                                int Order = count + 1;
                                var Results1 = from row in DtDataSelect1.AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 16 + dt1.Rows.Count])) && (row.Field<string>("PMonth") == Convert.ToString(FlxGrdSalaryProcess[i, 4])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[i, count + 15 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                                }
                                else
                                {
                                    FlxGrdSalaryProcess[i, count + 15 + dt1.Rows.Count] = 0;
                                }
                                Found1.Rows.Clear();
                            }

                            FlxGrdSalaryProcess[i, colcount] = DtDataSelect.Rows[i - 1]["Remarks"];
                        }
                        FlxGrdSalaryProcess.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        for (int c = 8; c < FlxGrdSalaryProcess.Cols.Count; c++)
                        {
                            //if (c != 15)
                            //{
                                FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, c);
                                FlxGrdSalaryProcess.SubtotalPosition = SubtotalPositionEnum.BelowData;
                          //  }
                        }
                    }
                }
                else
                {
                    dt.Rows.Clear();
                    int ToMonthNo = CmbToMonth.SelectedIndex + 1;
                    int FromMonthNo = CmbFromMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);
                    string FromYear = Convert.ToString(txtfromyear.Text);
                    dt = BL.SelectSalaryProcessCumRpt(TxtDeptCode.Text, FromMonthNo.ToString(), txtfromyear.Text, ToMonthNo.ToString(), TxtYear.Text, TxtEmployeeCode.Text, "Summary", TxtBvCode.Text, TxtContractCode.Text);

                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Cols.Count = 39;
                    FlxGrdSalaryProcess.Cols.Frozen = 3;
                    int colcount = 7; 

                    FlxGrdSalaryProcess[0, 1] = "Empolyee Code";
                    FlxGrdSalaryProcess[0, 2] = "Empolyee Name";
                    FlxGrdSalaryProcess[0, 3] = "DateOf Join";
                    FlxGrdSalaryProcess[0, 4] = "Designation";
                    FlxGrdSalaryProcess[0, 5] = "Department Name";


                    FlxGrdSalaryProcess[0, 6] = "Total days";
                    FlxGrdSalaryProcess[0, 7] = "Worked Days";
                    FlxGrdSalaryProcess[0, 8] = "Absent Days";
                    FlxGrdSalaryProcess[0, 9] = "PaidHoliday Count";
                    FlxGrdSalaryProcess[0, 10] = "No Of Holidays";
                    //FlxGrdSalaryProcess[0, 6] = "Bussiness Vertical";
                    FlxGrdSalaryProcess[0, 11] = "BASIC";
                    FlxGrdSalaryProcess[0, 12] = "DEARNESS ALLOWANCE";
                    FlxGrdSalaryProcess[0, 13] = "HOUSE RENT ALLOWANCE";
                    FlxGrdSalaryProcess[0, 14] = "CONVEYANCE";
                    FlxGrdSalaryProcess[0, 15] = "SPECIAL ALLOWANCE";
                    FlxGrdSalaryProcess[0, 16] = "Washing Allowance";
                    FlxGrdSalaryProcess[0, 17] = "Education Allowance";
                    FlxGrdSalaryProcess[0, 18] = "PETROL ALLOWANCE";
                    FlxGrdSalaryProcess[0, 19] = "Other Earnings";
                    FlxGrdSalaryProcess[0, 20] = "Night Shift Allowance";
                    FlxGrdSalaryProcess[0, 21] = "attendances bonus";
                    FlxGrdSalaryProcess[0, 22] = "OT Hours";
                    FlxGrdSalaryProcess[0, 23] = "OT Salary";
                    FlxGrdSalaryProcess[0, 24] = "Gross";
                    FlxGrdSalaryProcess[0, 25] = "Gross Total";
                    FlxGrdSalaryProcess[0, 26] = "PF WAGES";
                    FlxGrdSalaryProcess[0, 27] = "PF Dedution";
                    FlxGrdSalaryProcess[0, 28] = "ESI Deduction";
                    FlxGrdSalaryProcess[0, 29] = "LOAN";
                    FlxGrdSalaryProcess[0, 30] = "Late Lop";
                    FlxGrdSalaryProcess[0, 31] = "Professional Tax";
                    FlxGrdSalaryProcess[0, 32] = "UNION DEDUCTION";
                    FlxGrdSalaryProcess[0, 33] = "Suspence & Phone";
                    FlxGrdSalaryProcess[0, 34] = "CANTEEN-DEDUCTION";
                    FlxGrdSalaryProcess[0, 35] = "Income Tax";
                    FlxGrdSalaryProcess[0, 36] = "Total Dedution";
                    FlxGrdSalaryProcess[0, 37] = "TRAVEL REIMBURSEMENT";
                    FlxGrdSalaryProcess[0, 38] = "Net Salary";
                    //FlxGrdSalaryProcess[034, 35] = "Earning Amount";
                    //FlxGrdSalaryProcess[0, 36] = "ActualAmount Amount";
                    FlxGrdSalaryProcess.Cols[1].Visible = true;

                    //DataTable dt1 = new DataTable();
                    //dt1 = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                    //colcount = colcount + dt1.Rows.Count;
                    //FlxGrdSalaryProcess.Cols.Count = colcount;
                    //if (dt.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < dt.Rows.Count; i++)
                    //    {
                    //        FlxGrdSalaryProcess[0, i + 7 ] = dt1.Rows[i]["Description"].ToString();
                    //    }
                    //}

                    if (dt.Rows.Count > 0)
                    {
                        int j = 1;
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            j = j + 2;
                            FlxGrdSalaryProcess.Rows.Add();
                            FlxGrdSalaryProcess[i, 1] = dt.Rows[i - 1]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i, 2] = dt.Rows[i - 1]["EmployeeName"].ToString();
                            FlxGrdSalaryProcess[i, 3] = Convert.ToDateTime(dt.Rows[i - 1]["DateOfJoin"]).ToString("dd/MM/yyyy");
                            FlxGrdSalaryProcess[i, 4] = dt.Rows[i - 1]["Designationname"].ToString(); //SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", dt.Rows[i - 1]["DesignationCode"].ToString());
                            FlxGrdSalaryProcess[i, 5] = dt.Rows[i - 1]["DepartmentName"].ToString(); //SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", dt.Rows[i - 1]["DepartmentCode"].ToString());
                            //FlxGrdSalaryProcess[i, 6] = SW.SWGet_Name("BussinessDivName", "tbl_bussinessdivision", "BussinessDivCode", Convert.ToString(dt.Rows[i - 1]["BussinessDivisionCode"]));

                            FlxGrdSalaryProcess[i, 6] = dt.Rows[i - 1]["TotalDays"];
                            FlxGrdSalaryProcess[i, 7] = dt.Rows[i - 1]["WorkedDays"];
                            FlxGrdSalaryProcess[i, 8] = dt.Rows[i - 1]["AbsentDays"];
                            FlxGrdSalaryProcess[i, 9] = dt.Rows[i - 1]["PaidHolidayCount"];
                            FlxGrdSalaryProcess[i, 10] = dt.Rows[i - 1]["NoOfHolidays"];
                            
                            
                            FlxGrdSalaryProcess[i, 11] = dt.Rows[i - 1]["BASIC"];
                            FlxGrdSalaryProcess[i, 12] = dt.Rows[i - 1]["DA"];
                            FlxGrdSalaryProcess[i, 13] = dt.Rows[i - 1]["HRA"];
                            FlxGrdSalaryProcess[i, 14] = dt.Rows[i - 1]["CONV"];
                            FlxGrdSalaryProcess[i, 15] = dt.Rows[i - 1]["SPLALL"];
                            FlxGrdSalaryProcess[i, 16] = dt.Rows[i - 1]["WASHALL"];
                            FlxGrdSalaryProcess[i, 17] = dt.Rows[i - 1]["EDUALL"];
                            FlxGrdSalaryProcess[i, 18] = dt.Rows[i - 1]["PA"];
                            FlxGrdSalaryProcess[i, 19] = dt.Rows[i - 1]["SUNDAYOT"];
                            FlxGrdSalaryProcess[i, 20] = dt.Rows[i - 1]["NIGHTSHIFTAL"];
                            FlxGrdSalaryProcess[i, 21] = dt.Rows[i - 1]["ATTBONUS"];
                            FlxGrdSalaryProcess[i, 22] = dt.Rows[i - 1]["OTH"];
                            FlxGrdSalaryProcess[i, 23] = dt.Rows[i - 1]["OTAMOUNT"];
                            FlxGrdSalaryProcess[i, 24] = dt.Rows[i - 1]["DUMMYGROSS"];
                            FlxGrdSalaryProcess[i, 25] = dt.Rows[i - 1]["GROSS"];
                            FlxGrdSalaryProcess[i, 26] = dt.Rows[i - 1]["PFWAGE"];
                            FlxGrdSalaryProcess[i, 27] = dt.Rows[i - 1]["PF"];
                            FlxGrdSalaryProcess[i, 28] = dt.Rows[i - 1]["ESI"];
                            FlxGrdSalaryProcess[i, 29] = dt.Rows[i - 1]["LOAN"];
                            FlxGrdSalaryProcess[i, 30] = dt.Rows[i - 1]["LATE"];
                            FlxGrdSalaryProcess[i, 31] = dt.Rows[i - 1]["PT"];
                            FlxGrdSalaryProcess[i, 32] = dt.Rows[i - 1]["UNION"];
                            FlxGrdSalaryProcess[i, 33] = dt.Rows[i - 1]["SUSPENCE"];
                            FlxGrdSalaryProcess[i, 34] = dt.Rows[i - 1]["CANTEEN"];
                            FlxGrdSalaryProcess[i, 35] = dt.Rows[i - 1]["IT"];
                            FlxGrdSalaryProcess[i, 36] = dt.Rows[i - 1]["TOTALDEDN"];
                            FlxGrdSalaryProcess[i, 37] = dt.Rows[i - 1]["TRAVEL"];
                            FlxGrdSalaryProcess[i, 38] = dt.Rows[i - 1]["NS"];
                            //FlxGrdSalaryProcess[i34, 35] = dt.Rows[i - 1]["EarningsAmount"].ToString();
                            //FlxGrdSalaryProcess[i, 36] = dt.Rows[i - 1]["ActualAmount"];




                            //DataTable Found1 = new DataTable();
                            //for (int count = 0; count < dt.Rows.Count; count++)
                            //{
                            //    int Order = count + 1;
                            //    var Results1 = from row in dt.AsEnumerable()
                            //                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])))
                            //                   select row;
                            //    if (Results1.Any())
                            //    {
                            //        Found1 = Results1.CopyToDataTable();
                            //    }
                            //    if (Found1.Rows.Count > 0)
                            //    {
                            //        FlxGrdSalaryProcess[i, count + 16] = Found1.Rows[0]["EarningsAmount"];
                            //    }
                            //    else
                            //    {
                            //        FlxGrdSalaryProcess[i, count + 16] = 0;
                            //    }
                            //    Found1.Rows.Clear();
                            //}

                        }
                    }
                    FlxGrdSalaryProcess.AutoSizeCols();
                    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                }
            }
           
        }




        private void FlxGrdSalaryProcess_Click(object sender, EventArgs e)
        {

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxGrdSalaryProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdSalaryProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
            if ( TxtYear.Text != "" && CmbToMonth.Text != "")
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Month and Year should not be empty");
            }
        }


        private void TxtDeptCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                        {
                            Callsearch("Department");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Month and Year should not be empty");
                        }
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

        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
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

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, FlxGrdSalaryProcess.Rows.Count, FlxGrdSalaryProcess.Cols.Count);
            dt.Rows.Clear();
            FlxGrdSalaryProcess.Rows.Count = 1;
            DtDataSelect.Rows.Clear();
            CmbCategory.SelectedIndex = -1;
            CmbToMonth.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            comboBox1.SelectedIndex = -1;
            CmbPf.SelectedIndex = -1;
            CmbFromMonth.SelectedIndex = -1;
            CmbEmpcat.SelectedIndex = -1;
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtYear.Clear();
            TxtContractCode.Clear();
           
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            TxtBvCode.Clear();
            TxtBussinessVerticalName.Clear();
            CmbEmpcat.SelectedIndex =- 1;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            //TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int ToMonthNo = CmbToMonth.SelectedIndex + 1;
            int FromMonthNo = CmbFromMonth.SelectedIndex + 1;
            if (CmbToMonth.Text != "")
            {
                //if (FromMonthNo > ToMonthNo)
                //{
                //    MessageBox.Show("From Month should not be greater Than To Month", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    CmbFromMonth.SelectedIndex = 0;
                //    return;
                //}
            }
        }

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, FlxGrdSalaryProcess.Rows.Count, FlxGrdSalaryProcess.Cols.Count);
            dt.Rows.Clear();
            FlxGrdSalaryProcess.Rows.Count = 1;
            DtDataSelect.Rows.Clear();
            CmbCategory.SelectedIndex = -1;
            CmbToMonth.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            CmbPf.SelectedIndex = -1;
            CmbFromMonth.SelectedIndex = -1;
            CmbEmpcat.SelectedIndex = -1;
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtYear.Clear();
            TxtContractCode.Clear();
           
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            TxtBvCode.Clear();

            TxtBussinessVerticalName.Clear();
            CmbEmpcat.SelectedIndex = -1;
            if (comboBox1.Text == "Detailed")
            {
                TxtBvCode.Visible = false;
                TxtBussinessVerticalName.Visible = false;
                TxtContractCode.Visible = false;
                TxtDeptCode.Visible = false;
                TxtDeptName.Visible = false;
                label1.Visible = false;
                label5.Visible = false;
                label7.Visible = false;
            }
            else
            {
                TxtBvCode.Visible = false;
                TxtBussinessVerticalName.Visible = false;
                TxtContractCode.Visible = true;
                TxtDeptCode.Visible = true;
                TxtDeptName.Visible = true;
                label1.Visible = true;
                label5.Visible = true;
                label7.Visible = false;
            }
            
        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            if ( TxtYear.Text != "" && CmbToMonth.Text != "")
            {
                if (TxtYear.Text != "" && CmbToMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
        }

        private void TxtContractCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                    {
                        Callsearch("ContractWorker");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtContractCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
            e.Handled = true;
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void CmbEmpcat_SelectedIndexChanged(object sender, EventArgs e)
        {
            CmbPf.SelectedIndex = -1;
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtContractCode.Clear();
          
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void TxtContractCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            if ( TxtYear.Text != "" && CmbToMonth.Text != "")
            {
                Callsearch("EmployeeCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Month and Year should not be empty");
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                    {
                        Callsearch("EmployeeCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtYear.Text != "" && CmbToMonth.Text != "")
                {
                    Callsearch("EmployeeCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
            e.Handled = true;
        }

        private void GrpBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtContractName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDeptName_TextChanged(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TxtDeptCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void SalaryProcessCumRpt_FormClosing(object sender, FormClosingEventArgs e)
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
            this.Hide();
        }

        private void TxtBussinessVerticalName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "" && CmbToMonth.Text != "")
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBussinessVerticalName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                        {
                            Callsearch("BussinessVertical");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Month and Year should not be empty");
                        }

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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBussinessVerticalName_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if ( TxtYear.Text != "" && CmbToMonth.Text != "")
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
                    }

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBvCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BussinessVertical");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBvCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBvCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProCumRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbFromMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            int ToMonthNo = CmbToMonth.SelectedIndex + 1;
            int FromMonthNo = CmbFromMonth.SelectedIndex + 1;
            if (CmbToMonth.Text != "")
            {
                //if (FromMonthNo > ToMonthNo)
                //{
                //    MessageBox.Show("From Month should not be greater Than To Month", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    CmbFromMonth.SelectedIndex = 0;
                //    return;
                //}
            }
        }

       
    }
}
