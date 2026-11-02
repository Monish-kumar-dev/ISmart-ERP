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
    public partial class EmployeeMealCount : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        public EmployeeMealCount()
        {
            InitializeComponent();
        }

        private void EmployeeReport_Load(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);


            if (ChckTotal.Checked == true)
            {
                dt = BL.EmployeeMealCount(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtCompanyId.Text, TxtFrom.Text, TxtTo.Text, "Select1");
            }
            else
            {
                dt = BL.EmployeeMealCount(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtCompanyId.Text, TxtFrom.Text, TxtTo.Text, "Select");
            }
            FlxFill();

            //if (ChckTotal.Checked == true)
            //{
            //    if (dt.Rows.Count > 0)
            //    {
            //        for (int j = 0, i = 1; j < dt.Rows.Count; i++, j++)
            //        {
            //            FlxPurcIndex.Rows.Add();
            //            FlxPurcIndex[i, 1] = dt.Rows[j]["AttendanceDate"].ToString();
            //            FlxPurcIndex[i, 2] = dt.Rows[j]["WeekdayName"].ToString();
            //            FlxPurcIndex[i, 3] = dt.Rows[j]["TotalBreakfast"].ToString();
            //            FlxPurcIndex[i, 4] = dt.Rows[j]["TotalLunch"].ToString();
            //            FlxPurcIndex[i, 5] = dt.Rows[j]["TotalDinner"].ToString();
            //            FlxPurcIndex[i, 6] = dt.Rows[j]["TotalSupper"].ToString();
                  


            //        }

            //        SW.SWRowHeaderNoComp(FlxPurcIndex);
            //        FlxPurcIndex.AutoSizeCols();
            //    }
            //}
            if (ChckTotal.Checked == true)
            {
                if (dt.Rows.Count > 0)
                {
                    decimal totalBreakfast = 0, totalLunch = 0, totalDinner = 0, totalSupper = 0;

                    // Loop through each data row
                    for (int j = 0, i = 1; j < dt.Rows.Count; i++, j++)
                    {
                        FlxPurcIndex.Rows.Add();
                        FlxPurcIndex[i, 1] = dt.Rows[j]["AttendanceDate"].ToString();
                        FlxPurcIndex[i, 2] = dt.Rows[j]["WeekdayName"].ToString();
                        FlxPurcIndex[i, 3] = dt.Rows[j]["TotalBreakfast"].ToString();
                        FlxPurcIndex[i, 4] = dt.Rows[j]["TotalLunch"].ToString();
                        FlxPurcIndex[i, 5] = dt.Rows[j]["TotalDinner"].ToString();
                        FlxPurcIndex[i, 6] = dt.Rows[j]["TotalSupper"].ToString();

                        // accumulate totals
                        totalBreakfast += Convert.ToDecimal(dt.Rows[j]["TotalBreakfast"]);
                        totalLunch += Convert.ToDecimal(dt.Rows[j]["TotalLunch"]);
                        totalDinner += Convert.ToDecimal(dt.Rows[j]["TotalDinner"]);
                        totalSupper += Convert.ToDecimal(dt.Rows[j]["TotalSupper"]);
                    }

                    // after loop, add a total row
                    FlxPurcIndex.Rows.Add();
                    int totalRowIndex = dt.Rows.Count + 1;  // because i started at 1
                    FlxPurcIndex[totalRowIndex, 1] = "TOTAL";
                    FlxPurcIndex[totalRowIndex, 3] = totalBreakfast.ToString();
                    FlxPurcIndex[totalRowIndex, 4] = totalLunch.ToString();
                    FlxPurcIndex[totalRowIndex, 5] = totalDinner.ToString();
                    FlxPurcIndex[totalRowIndex, 6] = totalSupper.ToString();

                    //SW.SWRowHeaderNoComp(FlxPurcIndex);
                    //FlxPurcIndex.AutoSizeCols();

                    CellStyle totalStyle = FlxPurcIndex.Styles.Add("TotalRowStyle");
                    totalStyle.BackColor = Color.LightGray;   // grey background
                    totalStyle.ForeColor = Color.Black;       // text colour
                    totalStyle.Font = new Font(FlxPurcIndex.Font, FontStyle.Bold); // bold text

                    // Apply the style to the entire TOTAL row
                    FlxPurcIndex.Rows[totalRowIndex].Style = FlxPurcIndex.Styles["TotalRowStyle"];

                    // Additional formatting if needed
                    SW.SWRowHeaderNoComp(FlxPurcIndex);
                    FlxPurcIndex.AutoSizeCols();
                }
            }

            else
            {
                if (dt.Rows.Count > 0)
                {
                    for (int j = 0, i = 1; j < dt.Rows.Count; i++, j++)
                    {
                        FlxPurcIndex.Rows.Add();
                        FlxPurcIndex[i, 1] = dt.Rows[j]["EmployeeCode"].ToString();
                        FlxPurcIndex[i, 2] = dt.Rows[j]["EmployeeName"].ToString();
                        FlxPurcIndex[i, 3] = dt.Rows[j]["DepartmentId"].ToString();
                        FlxPurcIndex[i, 4] = dt.Rows[j]["DepartmentFName"].ToString();
                        FlxPurcIndex[i, 5] = dt.Rows[j]["Breakfast"].ToString();
                        FlxPurcIndex[i, 6] = dt.Rows[j]["Lunch"].ToString();
                        FlxPurcIndex[i, 7] = dt.Rows[j]["Dinner"].ToString();
                        FlxPurcIndex[i, 8] = dt.Rows[j]["Supper"].ToString();
                        FlxPurcIndex[i, 9] = dt.Rows[j]["AttendanceDate"].ToString();


                    }

                    SW.SWRowHeaderNoComp(FlxPurcIndex);
                    FlxPurcIndex.AutoSizeCols();
                }

            }
        }
        private void FlxFill()
        {
            if (ChckTotal.Checked == true)
            {
                FlxPurcIndex.Cols.Count = 7;
                FlxPurcIndex.Rows.Count = 1;
                FlxPurcIndex.Clear();
                FlxPurcIndex[0, 0] = "SLNO";
                FlxPurcIndex[0, 1] = "DATE";
                FlxPurcIndex[0, 2] = "DAYS";
                FlxPurcIndex[0, 3] = "BREAKFAST";
                FlxPurcIndex[0, 4] = "LUNCH";
                FlxPurcIndex[0, 5] = "DINNER";
                FlxPurcIndex[0, 6] = "SUPPER";
                
            }
            else
            {
                FlxPurcIndex.Cols.Count = 10;
                FlxPurcIndex.Rows.Count = 1;
                FlxPurcIndex.Clear();
                FlxPurcIndex[0, 0] = "SLNO";
                FlxPurcIndex[0, 1] = "EMPLOYEE CODE";
                FlxPurcIndex[0, 2] = "EMPLOYEE NAME";
                FlxPurcIndex[0, 3] = "DEPARTMENT CODE";
                FlxPurcIndex[0, 4] = "DEPARTMENT NAME";
                FlxPurcIndex[0, 5] = "BREAKFAST";
                FlxPurcIndex[0, 6] = "LUNCH";
                FlxPurcIndex[0, 7] = "DINNER";
                FlxPurcIndex[0, 8] = "SUPPER";
                FlxPurcIndex[0, 9] = "DATE";
            }
           
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                    string str = "select distinct EmployeeCode,EmployeeName from etimetracklite1.dbo.Employees  where 1=1 ";
                   
                    if (TxtDeptCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "DepartmentId=" + "'" + TxtDeptCode.Text + "'";
                        }
                    if (TxtCompanyId.Text != "")
                    {
                        str = str + " " + "and" + " " + "CompanyId=" + "'" + TxtCompanyId.Text + "'";
                    }

                    SW.SWComSearch(str, "Employee", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Department":
                    string str1 = "select distinct a.DepartmentId,a.DepartmentFName from etimetracklite1.dbo.Departments a inner join etimetracklite1.dbo.Employees b on a.DepartmentId=b.DepartmentId"; 
                    if (TxtEmpCode.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "b.EmployeeCode=" + "'" + TxtEmpCode.Text + "'";
                      }
                    if (TxtCompanyId.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "b.CompanyId=" + "'" + TxtCompanyId.Text + "'";
                    }
                 
                    SW.SWComSearch(str1, "Department", " a.DepartmentId", "a.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   break;


                case "Company":
                    string str2 = "select distinct a.CompanyId,a.CompanyFName from etimetracklite1.dbo.Companies a inner join etimetracklite1.dbo.Employees b on a.CompanyId=b.CompanyId"; 
                
                    if (TxtEmpCode.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "b.EmployeeCode=" + "'" + TxtEmpCode.Text + "'";
                       }
                    if (TxtDeptCode.Text != "")
                    {
                        str2 = str2 + " " + "and" + " " + "b.DepartmentId=" + "'" + TxtDeptCode.Text + "'";
                    }

                    SW.SWComSearch(str2, "Company", " a.CompanyId", "a.CompanyFName", this, "where", "Company Id ", "Company Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmpCode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    break;
                case "Department":
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    break;

                case "Company":
                    TxtCompanyId.Text = FrmView.listvar;
                    TxtCompanyName.Text = FrmView.ListSubVar;
                    break;
            }
        }
        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtEmpCode.Clear();
                        TxtEmpName.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtEmpCode.Clear();
                    TxtEmpName.Clear();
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

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDeptCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtDeptCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    if (e.KeyCode == Keys.Back)
                    {
                        TxtDeptCode.Clear();
                        TxtDeptName.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtDeptCode.Clear();
                    TxtDeptName.Clear();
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

        private void TxtDeptCode_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FlxPurcIndex.DataSource = null;
            FlxPurcIndex.Rows.Count = 1;
            //CmbType.SelectedIndex = -1;
            //CmbCat.SelectedIndex = -1;
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            
            TxtCompanyName.Clear();
            TxtCompanyId.Clear();
        
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxPurcIndex.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        //private void CmbType_Enter(object sender, EventArgs e)
        //{
        //    String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
        //   // dt = BL.EmployeeReport(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, "", CmbCat.Text, "Select1");
        //    dt = BL.EmployeeReport(Employeecode, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, "", CmbCat.Text, "Select1");
        //    if (dt.Rows.Count > 0)
        //    {
        //        CmbType.Items.Clear();
        //        for (int i = 0; i < dt.Rows.Count; i++)
        //        {
        //            CmbType.Items.Add(dt.Rows[i]["EmployeeType"].ToString());
        //        }
        //    }
        //}

        //private void CmbCat_Enter(object sender, EventArgs e)
        //{
        //    String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
        //   // dt = BL.EmployeeReport(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text,CmbType.Text, "", "Select2");
        //    dt = BL.EmployeeReport(Employeecode, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, CmbType.Text, "", "Select2");
        //    if (dt.Rows.Count > 0)
        //    {
        //        CmbCat.Items.Clear();
        //        for (int i = 0; i < dt.Rows.Count; i++)
        //        {
        //            CmbCat.Items.Add(dt.Rows[i]["EmployeeCategory"].ToString());
        //        }
        //    }
        //}

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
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

        private void TxtCompanyId_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Company");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMealCount");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDeptCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmpName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDeptName_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblF11_Click(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void ChckTotal_CheckedChanged(object sender, EventArgs e)
        {
            if (ChckTotal.Checked == true)
            {
                label1.Visible = false;
                TxtEmpCode.Visible = false;
                TxtEmpName.Visible = false;
                LblF11.Visible = false;
            }
        }

      
        

      
    }
}
