using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using iTextSharp.text;
using iTextSharp.text.pdf;
using System.Windows.Forms;
using System.IO;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class SalaryProcessRpt : Form
    {
        SWOTCommon SW=new SWOTCommon();
        Blayer BL = new Blayer();
        string StrAction = "";
        System.Data.DataTable DtDataSelect = new System.Data.DataTable();

        public SalaryProcessRpt()
        {
            InitializeComponent();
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
        private void SalaryProcessRpt_Load(object sender, EventArgs e)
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
                TxtContractName.Enabled = false;
                TxtEmployeeCode.Enabled = false;
                TxtEmployeeName.Enabled = false;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Department":
                    string Str = "Select distinct c.DepartmentCode,c.DepartmentName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_DepartmentMaster c  WHERE b.DepartmentCode=c.DepartmentCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "' and a.LocationCode='" + CmbCategory.Text + "'";

                    if (TxtEmployeeCode.Text != "")
                    {
                        Str += "and a.EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    }
                    if (TxtContractCode.Text != "")
                    {
                        Str += "and b.ContractCode='" + TxtContractCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    SW.SWComSearch(Str, "Department", "c.DepartmentCode", "c.DepartmentName", this, "WHERE", "Department Code", "Department Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ContractWorker":
                    Str = "Select distinct c.ContractCode,c.VendorCode,c.VendorName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_ContractWorker c  WHERE b.ContractCode=c.ContractCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "' and a.LocationCode='" + CmbCategory.Text + "'";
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
                    SW.SWComSearch(Str, "ContractWorker", "c.ContractCode", "c.VendorCode", this, "where", "Contract Code", "Vendor Code", "Asc", "c.VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EmployeeCode":
                    //Str = "Select distinct b.EmployeeCode,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "' and a.LocationCode='" + CmbCategory.Text + "'";
                    Str = "Select distinct b.SwapCardNo,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "' and a.LocationCode='" + CmbCategory.Text + "'";
                  
                    if (TxtDeptCode.Text != "")
                    {
                        Str += "and b.DepartmentCode='" + TxtDeptCode.Text + "'";
                    }

                    if (TxtContractCode.Text != "")
                    {
                        Str += "and b.ContractCode='" + TxtContractCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    SW.SWComSearch(Str, "EmployeeCode", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbCategory.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        FlxGrdSalaryProcess.Rows.Count = 1;
                        if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "Category", CmbCategory.Text) == false)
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
                    TxtContractName.Text = FrmView.ListSubVar1;
                    break;

                case "EmployeeCode":
                     TxtEmployeeCode.Text = FrmView.listvar;
                     TxtEmployeeName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           
            // if (SW.ValidateForm(this))
            //{
            //    DataTable dt = new DataTable();
            //    int MonthNo = CmbMonth.SelectedIndex + 1;
            //    string Year = Convert.ToString(TxtYear.Text);
            //  //  DtDataSelect = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, Year, "", TxtDeptCode.Text, comboBox1.Text);
            //    //if (DtDataSelect.Rows.Count > 0)
            //    //{

            //    FlxGrdSalaryProcess.Rows.Count = 1;
            //    FlxGrdSalaryProcess.Cols.Frozen = 3;
            //    int colcount = 13;
             

            //    //DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
            //    //colcount = colcount + dt1.Rows.Count;
            //    //FlxGrdSalaryProcess.Cols.Count = colcount;

            //    //dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
            //    //colcount = colcount + dt.Rows.Count;
            //    //FlxGrdSalaryProcess.Cols.Count = colcount;

            //    FlxGrdSalaryProcess[0, 1] = "Swap Card No";
            //    FlxGrdSalaryProcess[0, 2] = "Empolyee Code";
            //    FlxGrdSalaryProcess[0, 3] = "Empolyee Name";
            //    FlxGrdSalaryProcess[0, 4] = "Date Of Join";
            //    FlxGrdSalaryProcess[0, 5] = "Department";
            //    FlxGrdSalaryProcess[0, 6] = "Designation";
            //    FlxGrdSalaryProcess[0, 7] = "Month Days";
            //    //FlxGrdSalaryProcess[0, 8] = "Total Days";
            //    FlxGrdSalaryProcess[0, 8] = "No Of Holiday";
            //    FlxGrdSalaryProcess[0, 9] = "Worked Days";
            //    FlxGrdSalaryProcess[0, 10] = "Absent Days";
            //    FlxGrdSalaryProcess[0, 11] = "Paid Holiday Days";
            //    FlxGrdSalaryProcess[0, 12] = "Salary Pay Days";
            //    FlxGrdSalaryProcess.Cols[1].Visible = false;

            //    //if (dt.Rows.Count > 0)
            //    //{
            //    //    int OrderCount = 10;
            //    //    for (int i = 0; i < dt.Rows.Count; i++)
            //    //    {
            //    //        if (dt1.Rows.Count > 0)
            //    //        {
            //    //            for (int j = 0; j < dt1.Rows.Count; j++)
            //    //            {
            //    //                if (dt.Rows[i]["ElementCode"].ToString() == dt1.Rows[j]["ElementCode"].ToString())
            //    //                {
            //    //                    OrderCount++;
            //    //                    FlxGrdSalaryProcess[0, OrderCount] = "Actual " + dt1.Rows[j]["Description"].ToString();
            //    //                }
            //    //            }
            //    //        }
            //    //        OrderCount++;
            //    //        FlxGrdSalaryProcess[0, OrderCount] = dt.Rows[i]["Description"].ToString();
            //    //    }
            //    //}



            //    DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
            //    colcount = colcount + dt1.Rows.Count;

            //    FlxGrdSalaryProcess.Cols.Count = colcount;
            //    if (dt1.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < dt1.Rows.Count; i++)
            //        {
            //            FlxGrdSalaryProcess[0, i + 13] = "Actual " + dt1.Rows[i]["Description"].ToString();
            //        }
            //    }

            //    dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
            //    colcount = colcount + dt.Rows.Count;
            //  //  colcount + 1 = colcount + dt.Rows.Count;
            //    //colcount = colcount + dt.Rows.Count;
            //    //colcount = colcount + dt.Rows.Count;
            //    //colcount = colcount + dt.Rows.Count;
            //    FlxGrdSalaryProcess.Cols.Count = colcount;
            //    if (dt.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < dt.Rows.Count; i++)
            //        {
            //            FlxGrdSalaryProcess[0, i + 13 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
            //        }
            //    }
            //    FlxGrdSalaryProcess.Cols.Count = colcount + 4;

            //    //FlxGrdSalaryProcess.Cols.Count = colcount + 5;

            //    FlxGrdSalaryProcess[0, colcount] = "Remarks";
            //    FlxGrdSalaryProcess[0, colcount + 1] = "E-WELFARE";
            //    FlxGrdSalaryProcess[0, colcount + 2] = "HOLIDAYALLOWANCENEW";
            //    FlxGrdSalaryProcess[0, colcount + 3] = "CANTEEN";
              

            //    System.Data.DataTable DtDataSelect = new System.Data.DataTable();
            //    DtDataSelect = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheck", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text,TxtEmployeeCode.Text);

            //    System.Data.DataTable DtDataSelect1 = new System.Data.DataTable();
            //    DtDataSelect1 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSub", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);

            //    System.Data.DataTable DtDataSelect2 = new System.Data.DataTable();
            //    DtDataSelect2 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSubActual", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);
               
             

            //    DataTable Found1 = new DataTable();
            //    if (DtDataSelect.Rows.Count > 0)
            //    {
            //        int j = 1;
            //        for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
            //        {
            //            j = j + 2;
            //            FlxGrdSalaryProcess.Rows.Add();
            //             FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
            //           // FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
            //            FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["SwapCardNo"].ToString();
            //            FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
            //            FlxGrdSalaryProcess[i, 4] = Convert.ToDateTime(DtDataSelect.Rows[i - 1]["DateOfJoin"]).ToString("dd/MM/yyyy");
            //            FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["DepartmentName"].ToString();
            //            FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["DesignationName"].ToString();
            //            FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["MonthDays"];
            //           // FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["TotalDays"];
            //            FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
            //            FlxGrdSalaryProcess[i, 9] = DtDataSelect.Rows[i - 1]["WorkedDays"];
            //            FlxGrdSalaryProcess[i, 10] = DtDataSelect.Rows[i - 1]["AbsentDays"];
            //            FlxGrdSalaryProcess[i, 11] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
            //            FlxGrdSalaryProcess[i, 12] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];


            //            for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
            //            {
            //                //var Results1 = from row in DtDataSelect2.AsEnumerable()
            //                //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 14])))
            //                //               select row;
            //                var Results1 = from row in DtDataSelect2.AsEnumerable()
            //                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 13])))
            //                               select row;
            //                if (Results1.Any())
            //                {
            //                    Found1 = Results1.CopyToDataTable();
            //                }
            //                if (Found1.Rows.Count > 0)
            //                {
            //                    FlxGrdSalaryProcess[i, count1 + 13] = Found1.Rows[0]["ActualAmount"];
            //                }
            //                else
            //                {
            //                    FlxGrdSalaryProcess[i, count1 + 13] = "0.00";
            //                }
            //                Found1.Rows.Clear();
            //            }



            //            for (int count = 0; count < dt.Rows.Count; count++)
            //            {
            //                int Order = count + 1;
            //                //var Results1 = from row in DtDataSelect1.AsEnumerable()
            //                //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i,2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 14 + dt1.Rows.Count])))
            //                //               select row;
            //                var Results1 = from row in DtDataSelect1.AsEnumerable()
            //                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 13 + dt1.Rows.Count])))
            //                               select row;
            //                if (Results1.Any())
            //                {
            //                    Found1 = Results1.CopyToDataTable();
            //                }
            //                if (Found1.Rows.Count > 0)
            //                {
            //                    FlxGrdSalaryProcess[i, count + 13 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
            //                }
            //                else
            //                {
            //                    FlxGrdSalaryProcess[i, count +13 + dt1.Rows.Count] = 0;
            //                }
            //                Found1.Rows.Clear();
            //            }

            //            FlxGrdSalaryProcess[i, colcount] = DtDataSelect.Rows[i - 1]["Remarks"];

            //            FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
            //            FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["HOLIDAYALLOWANCENEW"];
            //            FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Rows[i - 1]["FoodDeduction"];
            //            //FlxGrdSalaryProcess[i, colcount + 4] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
                        
            //        }
            //        FlxGrdSalaryProcess.AutoSizeCols();
            //        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);

            //    }
            //}


          if (SW.ValidateForm(this))
            {
                /*DataTable dt = new DataTable();
              int MonthNo = CmbMonth.SelectedIndex + 1;
              string Year = Convert.ToString(TxtYear.Text);
               
              FlxGrdSalaryProcess.Rows.Count = 1;
              FlxGrdSalaryProcess.Cols.Frozen = 3;
              int colcount = 13;
            //  int colcount = 12;


              //FlxGrdSalaryProcess[0, 1] = "Swap Card No";
              //FlxGrdSalaryProcess[0, 2] = "Empolyee Code";
              //FlxGrdSalaryProcess[0, 3] = "Empolyee Name";
              //FlxGrdSalaryProcess[0, 4] = "Date Of Join";
              //FlxGrdSalaryProcess[0, 5] = "Department";
              //FlxGrdSalaryProcess[0, 6] = "Designation";
              //FlxGrdSalaryProcess[0, 7] = "Month Days";
              ////FlxGrdSalaryProcess[0, 8] = "Total Days";
              //FlxGrdSalaryProcess[0, 8] = "No Of Holiday";
              //FlxGrdSalaryProcess[0, 9] = "Worked Days";
              //FlxGrdSalaryProcess[0, 10] = "Absent Days";
              ////FlxGrdSalaryProcess[0, 11] = "Paid Holiday Days";
              //FlxGrdSalaryProcess[0, 11] = "Salary Pay Days";
              //FlxGrdSalaryProcess.Cols[1].Visible = false;



              FlxGrdSalaryProcess[0, 1] = "Swap Card No";
              FlxGrdSalaryProcess[0, 2] = "Empolyee Code";
              FlxGrdSalaryProcess[0, 3] = "Empolyee Name";
              FlxGrdSalaryProcess[0, 4] = "Date Of Join";
              FlxGrdSalaryProcess[0, 5] = "Department";
              FlxGrdSalaryProcess[0, 6] = "Designation";
              FlxGrdSalaryProcess[0, 7] = "Month Days";
              FlxGrdSalaryProcess[0, 8] = "Total Days";
              FlxGrdSalaryProcess[0, 9] = "No Of Holiday";
              FlxGrdSalaryProcess[0, 10] = "Worked Days";
              FlxGrdSalaryProcess[0, 11] = "Absent Days";
              FlxGrdSalaryProcess[0, 12] = "Paid Holiday Days";
              FlxGrdSalaryProcess[0, 13] = "Salary Pay Days";
              FlxGrdSalaryProcess.Cols[1].Visible = false;



              DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
              colcount = colcount + dt1.Rows.Count;

              FlxGrdSalaryProcess.Cols.Count = colcount;
              if (dt1.Rows.Count > 0)
              {
                  for (int i = 0; i < dt1.Rows.Count; i++)
                  {
                     FlxGrdSalaryProcess[0, i + 13] = "Actual " + dt1.Rows[i]["Description"].ToString();
                     // FlxGrdSalaryProcess[0, i + 12] = "Actual " + dt1.Rows[i]["Description"].ToString();
                  }
              }

              dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
              colcount = colcount + dt.Rows.Count;
              //  colcount + 1 = colcount + dt.Rows.Count;
              //colcount = colcount + dt.Rows.Count;
              //colcount = colcount + dt.Rows.Count;
              //colcount = colcount + dt.Rows.Count;
              FlxGrdSalaryProcess.Cols.Count = colcount;
              if (dt.Rows.Count > 0)
              {
                  for (int i = 0; i < dt.Rows.Count; i++)
                  {
                     // FlxGrdSalaryProcess[0, i + 13 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                      FlxGrdSalaryProcess[0, i + 12 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                  }
              }
              FlxGrdSalaryProcess.Cols.Count = colcount + 4;

              //FlxGrdSalaryProcess.Cols.Count = colcount + 5;

              FlxGrdSalaryProcess[0, colcount] = "Remarks";
              FlxGrdSalaryProcess[0, colcount + 1] = "E-WELFARE";
              FlxGrdSalaryProcess[0, colcount + 2] = "HOLIDAYALLOWANCENEW";
              FlxGrdSalaryProcess[0, colcount + 3] = "CANTEEN";


              System.Data.DataTable DtDataSelect = new System.Data.DataTable();
              DtDataSelect = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheck", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);

              System.Data.DataTable DtDataSelect1 = new System.Data.DataTable();
              DtDataSelect1 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSub", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);

              System.Data.DataTable DtDataSelect2 = new System.Data.DataTable();
              DtDataSelect2 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSubActual", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);



              DataTable Found1 = new DataTable();
              if (DtDataSelect.Rows.Count > 0)
              {
                  int j = 1;
                  for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                  {
                      j = j + 2;
                      FlxGrdSalaryProcess.Rows.Add();
                      FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                      // FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                      FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["SwapCardNo"].ToString();
                      FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                      FlxGrdSalaryProcess[i, 4] = Convert.ToDateTime(DtDataSelect.Rows[i - 1]["DateOfJoin"]).ToString("dd/MM/yyyy");
                      FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["DepartmentName"].ToString();
                      FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["DesignationName"].ToString();
                      FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["MonthDays"];
                      // FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["TotalDays"];
                      FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                      FlxGrdSalaryProcess[i, 9] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                      FlxGrdSalaryProcess[i, 10] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                     // FlxGrdSalaryProcess[i, 11] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                      FlxGrdSalaryProcess[i, 11] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];







                      for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                      {
                          //var Results1 = from row in DtDataSelect2.AsEnumerable()
                          //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 14])))
                          //               select row;
                          var Results1 = from row in DtDataSelect2.AsEnumerable()
                                         where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 13])))
                                         select row;
                          if (Results1.Any())
                          {
                              Found1 = Results1.CopyToDataTable();
                          }
                          if (Found1.Rows.Count > 0)
                          {
                            FlxGrdSalaryProcess[i, count1 + 13] = Found1.Rows[0]["ActualAmount"];
                             // FlxGrdSalaryProcess[i, count1 + 12] = Found1.Rows[0]["ActualAmount"];
                          }
                          else
                          {
                              FlxGrdSalaryProcess[i, count1 + 13] = "0.00";
                              //FlxGrdSalaryProcess[i, count1 + 12] = "0.00";
                          }
                          Found1.Rows.Clear();
                      }



                      for (int count = 0; count < dt.Rows.Count; count++)
                      {
                          int Order = count + 1;
                          //var Results1 = from row in DtDataSelect1.AsEnumerable()
                          //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i,2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 14 + dt1.Rows.Count])))
                          //               select row;
                          var Results1 = from row in DtDataSelect1.AsEnumerable()
                                         where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 13 + dt1.Rows.Count])))
                                         select row;
                          if (Results1.Any())
                          {
                              Found1 = Results1.CopyToDataTable();
                          }
                          if (Found1.Rows.Count > 0)
                          {
                              FlxGrdSalaryProcess[i, count + 13 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                             // FlxGrdSalaryProcess[i, count + 12 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                          }
                          else
                          {
                              FlxGrdSalaryProcess[i, count + 13 + dt1.Rows.Count] = 0;
                              //FlxGrdSalaryProcess[i, count + 12 + dt1.Rows.Count] = 0;
                          }
                          Found1.Rows.Clear();
                      }

                      FlxGrdSalaryProcess[i, colcount] = DtDataSelect.Rows[i - 1]["Remarks"];

                      FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
                      FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["HOLIDAYALLOWANCENEW"];
                      FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Rows[i - 1]["FoodDeduction"];
                      //FlxGrdSalaryProcess[i, colcount + 4] = DtDataSelect.Rows[i - 1]["WelfareAmt"];

                  }
                  FlxGrdSalaryProcess.AutoSizeCols();
                  SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
          */
             DataTable dt = new DataTable();
                int MonthNo = CmbMonth.SelectedIndex + 1;
                string Year = Convert.ToString(TxtYear.Text);
              //  DtDataSelect = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, Year, "", TxtDeptCode.Text, comboBox1.Text);
                //if (DtDataSelect.Rows.Count > 0)
                //{

                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Cols.Frozen = 3;
                int colcount = 14;
             

                //DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                //colcount = colcount + dt1.Rows.Count;
                //FlxGrdSalaryProcess.Cols.Count = colcount;

                //dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                //colcount = colcount + dt.Rows.Count;
                //FlxGrdSalaryProcess.Cols.Count = colcount;

                FlxGrdSalaryProcess[0, 1] = "Swap Card No";
                FlxGrdSalaryProcess[0, 2] = "Empolyee Code";
                FlxGrdSalaryProcess[0, 3] = "Empolyee Name";
                FlxGrdSalaryProcess[0, 4] = "Date Of Join";
                FlxGrdSalaryProcess[0, 5] = "Department";
                FlxGrdSalaryProcess[0, 6] = "Designation";
                FlxGrdSalaryProcess[0, 7] = "Month Days";
                FlxGrdSalaryProcess[0, 8] = "Total Days";
                FlxGrdSalaryProcess[0, 9] = "No Of Holiday";
                FlxGrdSalaryProcess[0, 10] = "Worked Days";
                FlxGrdSalaryProcess[0, 11] = "Absent Days";
                FlxGrdSalaryProcess[0, 12] = "Paid Holiday Days";
                FlxGrdSalaryProcess[0, 13] = "Salary Pay Days";
                FlxGrdSalaryProcess.Cols[1].Visible = false;

                //if (dt.Rows.Count > 0)
                //{
                //    int OrderCount = 10;
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        if (dt1.Rows.Count > 0)
                //        {
                //            for (int j = 0; j < dt1.Rows.Count; j++)
                //            {
                //                if (dt.Rows[i]["ElementCode"].ToString() == dt1.Rows[j]["ElementCode"].ToString())
                //                {
                //                    OrderCount++;
                //                    FlxGrdSalaryProcess[0, OrderCount] = "Actual " + dt1.Rows[j]["Description"].ToString();
                //                }
                //            }
                //        }
                //        OrderCount++;
                //        FlxGrdSalaryProcess[0, OrderCount] = dt.Rows[i]["Description"].ToString();
                //    }
                //}



                DataTable dt1 = BL.SelectSalaryProcess("", "", "", "", "", "ActualCOLCount");
                colcount = colcount + dt1.Rows.Count;

                FlxGrdSalaryProcess.Cols.Count = colcount;
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        FlxGrdSalaryProcess[0, i + 14] = "Actual " + dt1.Rows[i]["Description"].ToString();
                    }
                }

                dt = BL.SelectSalaryProcess("", "", "", "", "", "COLCount");
                colcount = colcount + dt.Rows.Count;
              //  colcount + 1 = colcount + dt.Rows.Count;
                //colcount = colcount + dt.Rows.Count;
                //colcount = colcount + dt.Rows.Count;
                //colcount = colcount + dt.Rows.Count;
                FlxGrdSalaryProcess.Cols.Count = colcount;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGrdSalaryProcess[0, i + 14 + dt1.Rows.Count] = dt.Rows[i]["Description"].ToString();
                    }
                }
               // FlxGrdSalaryProcess.Cols.Count = colcount + 1;

                FlxGrdSalaryProcess.Cols.Count = colcount + 3;

                FlxGrdSalaryProcess[0, colcount] = "Remarks";


                FlxGrdSalaryProcess[0, colcount + 1] = "HI COUNT";
                FlxGrdSalaryProcess[0, colcount + 2] = "CANTEEN COUNT";
                //FlxGrdSalaryProcess[0, colcount + 3] = "PT Ammount";
                //FlxGrdSalaryProcess[0, colcount + 4] = "E-WELFARE";
              

                System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                DtDataSelect = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheck", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text,TxtEmployeeCode.Text);

                System.Data.DataTable DtDataSelect1 = new System.Data.DataTable();
                DtDataSelect1 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSub", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);

                System.Data.DataTable DtDataSelect2 = new System.Data.DataTable();
                DtDataSelect2 = BL.SelectSalaryProcessRpt(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "SelectDTCheckSubActual", TxtDeptCode.Text, comboBox1.Text, CmbEmpcat.Text, CmbPf.Text, TxtContractCode.Text, TxtEmployeeCode.Text);
               
             

                DataTable Found1 = new DataTable();
                if (DtDataSelect.Rows.Count > 0)
                {
                    int j = 1;
                    for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                    {
                        j = j + 2;
                        FlxGrdSalaryProcess.Rows.Add();
                         FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                       // FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                        FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["SwapCardNo"].ToString();
                        FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                        FlxGrdSalaryProcess[i, 4] = Convert.ToDateTime(DtDataSelect.Rows[i - 1]["DateOfJoin"]).ToString("dd/MM/yyyy");
                        FlxGrdSalaryProcess[i, 5] = DtDataSelect.Rows[i - 1]["DepartmentName"].ToString();
                        FlxGrdSalaryProcess[i, 6] = DtDataSelect.Rows[i - 1]["DesignationName"].ToString();
                        FlxGrdSalaryProcess[i, 7] = DtDataSelect.Rows[i - 1]["MonthDays"];
                        FlxGrdSalaryProcess[i, 8] = DtDataSelect.Rows[i - 1]["TotalDays"];
                        FlxGrdSalaryProcess[i, 9] = DtDataSelect.Rows[i - 1]["NoOfHolidays"];
                        FlxGrdSalaryProcess[i, 10] = DtDataSelect.Rows[i - 1]["WorkedDays"];
                        FlxGrdSalaryProcess[i, 11] = DtDataSelect.Rows[i - 1]["AbsentDays"];
                        FlxGrdSalaryProcess[i, 12] = DtDataSelect.Rows[i - 1]["PaidHolidayCount"];
                        FlxGrdSalaryProcess[i, 13] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];


                        for (int count1 = 0; count1 < dt1.Rows.Count; count1++)
                        {
                            //var Results1 = from row in DtDataSelect2.AsEnumerable()
                            //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 14])))
                            //               select row;
                            var Results1 = from row in DtDataSelect2.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count1 + 14])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlxGrdSalaryProcess[i, count1 + 14] = Found1.Rows[0]["ActualAmount"];
                            }
                            else
                            {
                                FlxGrdSalaryProcess[i, count1 + 14] = "0.00";
                            }
                            Found1.Rows.Clear();
                        }



                        for (int count = 0; count < dt.Rows.Count; count++)
                        {
                            int Order = count + 1;
                            //var Results1 = from row in DtDataSelect1.AsEnumerable()
                            //               where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i,2])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 14 + dt1.Rows.Count])))
                            //               select row;
                            var Results1 = from row in DtDataSelect1.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == Convert.ToString(FlxGrdSalaryProcess[i, 1])) && (row.Field<string>("Description") == Convert.ToString(FlxGrdSalaryProcess[0, count + 14 + dt1.Rows.Count])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlxGrdSalaryProcess[i, count + 14 + dt1.Rows.Count] = Found1.Rows[0]["EarningsAmount"];
                            }
                            else
                            {
                                FlxGrdSalaryProcess[i, count +14 + dt1.Rows.Count] = 0;
                            }
                            Found1.Rows.Clear();
                        }

                        FlxGrdSalaryProcess[i, colcount] = DtDataSelect.Rows[i - 1]["Remarks"];

                        FlxGrdSalaryProcess[i, colcount + 1] = DtDataSelect.Rows[i - 1]["HOLIDAYALLOWANCENEW"];
                        FlxGrdSalaryProcess[i, colcount + 2] = DtDataSelect.Rows[i - 1]["FoodDeduction"];
                        //FlxGrdSalaryProcess[i, colcount + 3] = DtDataSelect.Rows[i - 1]["PTAmount"];
                        //FlxGrdSalaryProcess[i, colcount + 4] = DtDataSelect.Rows[i - 1]["WelfareAmt"];
                        
                    }
                    FlxGrdSalaryProcess.AutoSizeCols();
                    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);

                    // ── TOTAL ROW ──────────────────────────────────────────────
                    int totalRow = DtDataSelect.Rows.Count + 1;
                    FlxGrdSalaryProcess.Rows.Add();

                    FlxGrdSalaryProcess[totalRow, 3] = "Total";

                    int lastCol = FlxGrdSalaryProcess.Cols.Count - 1;

                    for (int col = 7; col <= lastCol; col++)
                    {
                        decimal colTotal = 0;
                        bool hasValue = false;
                        decimal cellValue = 0;

                        for (int row = 1; row < totalRow; row++)
                        {
                            string cellText = Convert.ToString(FlxGrdSalaryProcess[row, col]);
                            if (decimal.TryParse(cellText, out cellValue))
                            {
                                colTotal += cellValue;
                                hasValue = true;
                            }
                        }

                        if (hasValue)
                        {
                            FlxGrdSalaryProcess[totalRow, col] = Math.Round(colTotal, 2);
                        }
                    }
                    // ───────────────────────────────────────────────────────────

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
            else if (CmbPrint.Text == "Export To Pdf")
            {
                string selectedPageSize = TxtCmbSheetSize.Text;

                if (string.IsNullOrEmpty(selectedPageSize))
                {
                    MessageBox.Show("Please Select Page Size (A3 or A4)", "Warning",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "PDF (*.pdf)|*.pdf";
                sfd.FileName = "SalaryProcess_" + CmbMonth.Text + "_" + TxtYear.Text;

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        iTextSharp.text.Rectangle pageSize =
                            (selectedPageSize == "A3") ?
                            iTextSharp.text.PageSize.A3.Rotate() :
                            iTextSharp.text.PageSize.A4.Rotate();

                        iTextSharp.text.Document doc = new iTextSharp.text.Document(pageSize, 5f, 5f, 10f, 10f);

                        iTextSharp.text.pdf.PdfWriter writer =
                            iTextSharp.text.pdf.PdfWriter.GetInstance(doc,
                            new System.IO.FileStream(sfd.FileName, System.IO.FileMode.Create));

                        doc.Open();

                        int titleSize = selectedPageSize == "A3" ? 20 : 16;
                        int subTitleSize = selectedPageSize == "A3" ? 14 : 11;
                        int headerSize = selectedPageSize == "A3" ? 8 : 5;
                        int cellSize = selectedPageSize == "A3" ? 9 : 7;

                        iTextSharp.text.Font titleFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_BOLD, titleSize);
                        iTextSharp.text.Font subTitleFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_BOLD, subTitleSize);
                        iTextSharp.text.Font headerFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_BOLD, headerSize);
                        iTextSharp.text.Font cellFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA, cellSize);

                        
                        iTextSharp.text.Paragraph title = new iTextSharp.text.Paragraph("SALARY PROCESS REPORT", titleFont);
                        title.Alignment = iTextSharp.text.Element.ALIGN_CENTER;
                        doc.Add(title);

                        
                        iTextSharp.text.Paragraph subTitle = new iTextSharp.text.Paragraph(
                            "Month : " + CmbMonth.Text +
                            "   Year : " + TxtYear.Text +
                            "   Location : " + CmbCategory.Text +
                            "   Type : " + comboBox1.Text,
                            subTitleFont);

                        subTitle.Alignment = iTextSharp.text.Element.ALIGN_CENTER;
                        doc.Add(subTitle);

                        doc.Add(new iTextSharp.text.Paragraph(" "));

                        int totalCols = FlxGrdSalaryProcess.Cols.Count;
                        int totalRows = FlxGrdSalaryProcess.Rows.Count;
                        int fixedCols = FlxGrdSalaryProcess.Cols.Fixed;
                        int fixedRows = FlxGrdSalaryProcess.Rows.Fixed;

                        List<int> validCols = new List<int>();

                        
                        for (int col = fixedCols; col < totalCols; col++)
                        {
                            if (!FlxGrdSalaryProcess.Cols[col].Visible)
                                continue;

                            if (FlxGrdSalaryProcess.Cols[col].Width == 0)
                                continue;

                            bool hasData = false;

                            for (int row = fixedRows; row < totalRows; row++)
                            {
                                string val = Convert.ToString(FlxGrdSalaryProcess[row, col]).Trim();

                                if (!string.IsNullOrEmpty(val) && val != "0" && val != "0.00")
                                {
                                    hasData = true;
                                    break;
                                }
                            }

                            if (hasData)
                                validCols.Add(col);
                        }

                        int colCount = validCols.Count;

                        iTextSharp.text.pdf.PdfPTable table = new iTextSharp.text.pdf.PdfPTable(colCount);
                        table.WidthPercentage = 100;
                        table.HeaderRows = 1;
                        table.SplitRows = true;
                        table.SplitLate = false;

                       
                        float[] widths = new float[colCount];
                        for (int i = 0; i < colCount; i++)
                        {
                            int gridWidth = FlxGrdSalaryProcess.Cols[validCols[i]].Width;
                            widths[i] = (gridWidth > 0 ? gridWidth : 60) / 7f;
                        }
                        table.SetWidths(widths);

                       
                        for (int i = 0; i < colCount; i++)
                        {
                            string headerText = GetHeaderDisplayName(
                                Convert.ToString(FlxGrdSalaryProcess[0, validCols[i]]));

                            iTextSharp.text.pdf.PdfPCell cell =
                                new iTextSharp.text.pdf.PdfPCell(new iTextSharp.text.Phrase(headerText, headerFont));

                            cell.BackgroundColor = new iTextSharp.text.pdf.GrayColor(0.75f);
                            cell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_CENTER;
                            cell.VerticalAlignment = iTextSharp.text.Element.ALIGN_MIDDLE;
                            cell.Padding = 2f;

                         
                            cell.NoWrap = false;

                            table.AddCell(cell);
                        }

                     
                        for (int row = fixedRows; row < totalRows; row++)
                        {
                            for (int i = 0; i < colCount; i++)
                            {
                                string cellText = FormatCellValue(
                                    Convert.ToString(FlxGrdSalaryProcess[row, validCols[i]]));

                                iTextSharp.text.pdf.PdfPCell cell =
                                    new iTextSharp.text.pdf.PdfPCell(new iTextSharp.text.Phrase(cellText, cellFont));

                                cell.Padding = 2f;
                                cell.BorderWidth = 0.5f;

                                if (row % 2 == 0)
                                    cell.BackgroundColor = new iTextSharp.text.pdf.GrayColor(0.93f);
                                else
                                    cell.BackgroundColor = new iTextSharp.text.pdf.GrayColor(1f);

                                double numVal;
                                if (double.TryParse(cellText, out numVal))
                                {
                                    cell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_RIGHT;
                                   
                                    cell.NoWrap = false;
                                }
                                else
                                {
                                    cell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_LEFT;
                                    cell.NoWrap = false;
                                }

                                table.AddCell(cell);
                            }
                        }

                        doc.Add(table);

                        
                        doc.Add(new iTextSharp.text.Paragraph(" "));

                        iTextSharp.text.Paragraph footer = new iTextSharp.text.Paragraph(
                            "Generated On : " + DateTime.Now.ToString("dd/MM/yyyy hh:mm tt"),
                            iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA, 8));

                        footer.Alignment = iTextSharp.text.Element.ALIGN_RIGHT;
                        doc.Add(footer);

                        doc.Close();
                        writer.Close();

                        System.Diagnostics.Process.Start(sfd.FileName);

                        MessageBox.Show("PDF Exported Successfully!", "Success",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error exporting PDF: " + ex.Message,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private string GetHeaderDisplayName(string originalHeader)
        {
            return System.Text.RegularExpressions.Regex.Replace(
                originalHeader.Trim(), @"\s+", " ");
        }

        private string FormatCellValue(string cellText)
        {
            cellText = cellText.Trim();

            double numVal;
            if (double.TryParse(cellText, out numVal))
            {
                if (numVal == Math.Floor(numVal))
                    return ((long)numVal).ToString();
                else
                    return numVal.ToString("0.##");
            }

            return cellText;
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
            if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Location,Month and Year should not be empty");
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
                        if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                        {
                            Callsearch("Department");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Location,Month and Year should not be empty");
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
                    if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location,Month and Year should not be empty");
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
            DtDataSelect.Rows.Clear();
            CmbCategory.SelectedIndex = -1;
            CmbMonth.SelectedIndex = -1;
            CmbPrint.SelectedIndex = -1;
            comboBox1.SelectedIndex = -1;
            CmbPf.SelectedIndex = -1;
            CmbEmpcat.SelectedIndex = -1;
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtYear.Clear();
            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            CmbEmpcat.SelectedIndex =- 1;
            FlxGrdSalaryProcess.Rows.Count = 1;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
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
           
            
        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
            {
                if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location,Month and Year should not be empty");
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
                    if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("ContractWorker");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location,Month and Year should not be empty");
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
                if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location,Month and Year should not be empty");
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
            TxtContractName.Clear();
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
            if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("EmployeeCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Location,Month and Year should not be empty");
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("EmployeeCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location,Month and Year should not be empty");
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
                if (CmbCategory.Text != "" && TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("EmployeeCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalProRpt1");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location,Month and Year should not be empty");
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

        private void SalaryProcessRpt_FormClosing(object sender, FormClosingEventArgs e)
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
    }
}
