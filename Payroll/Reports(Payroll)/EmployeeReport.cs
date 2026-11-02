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
    public partial class EmployeeReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        public EmployeeReport()
        {
            InitializeComponent();
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

        }

        private void EmployeeReport_Load(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
           

          //  dt = BL.EmployeeReport(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, CmbType.Text, CmbCat.Text, "Select");
            dt = BL.EmployeeReport(Employeecode, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, CmbType.Text, CmbCat.Text, "Select");
            FlxFill();

            if (dt.Rows.Count > 0)
            {
                for (int j = 0, i = 1; j < dt.Rows.Count; i++, j++)
                {
                    FlxPurcIndex.Rows.Add();
                    FlxPurcIndex[i, 1] = dt.Rows[j]["EmployeeCategory"].ToString();
                    FlxPurcIndex[i, 2] = dt.Rows[j]["EmployeeType"].ToString();
                    //FlxPurcIndex[i, 3] = dt.Rows[j]["EmployeeCode"].ToString();
                    FlxPurcIndex[i, 3] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[j]["EmployeeCode"].ToString());
                    FlxPurcIndex[i, 4] = dt.Rows[j]["EmployeeName"].ToString();
                   // FlxPurcIndex[i, 5] = dt.Rows[j]["DepartmentCode"].ToString();
                    FlxPurcIndex[i, 5] = dt.Rows[j]["DepartmentName"].ToString();
                   // FlxPurcIndex[i, 7] = dt.Rows[j]["DesignationCode"].ToString();
                    FlxPurcIndex[i, 6] = dt.Rows[j]["DesignationName"].ToString();
                    FlxPurcIndex[i, 7] = dt.Rows[j]["Gender"].ToString();
                    if (dt.Rows[j]["DateOfBirth"].ToString() != "")
                    {
                        FlxPurcIndex[i, 8] = Convert.ToDateTime(dt.Rows[j]["DateOfBirth"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        FlxPurcIndex[i, 8] = "";
                    }
                    if (dt.Rows[j]["DateOfJoin"].ToString() != "")
                    {
                        FlxPurcIndex[i, 9] = Convert.ToDateTime(dt.Rows[j]["DateOfJoin"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        FlxPurcIndex[i, 9] = "";
                    }
                    FlxPurcIndex[i, 10] = dt.Rows[j]["PFNo"].ToString();
                    FlxPurcIndex[i, 11] = dt.Rows[j]["ESINo"].ToString();
                    FlxPurcIndex[i, 12] = dt.Rows[j]["SwapCardNo"].ToString();
                    FlxPurcIndex[i, 13] = dt.Rows[j]["SalaryACNo"].ToString();
                    FlxPurcIndex[i, 14] = dt.Rows[j]["PermtAddress1"].ToString();
                    FlxPurcIndex[i, 15] = dt.Rows[j]["PermtAddress2"].ToString();
                    FlxPurcIndex[i, 16] = dt.Rows[j]["PermtCity"].ToString();
                    FlxPurcIndex[i, 17] = dt.Rows[j]["PermtPincode"].ToString();
                    FlxPurcIndex[i, 18] = dt.Rows[j]["PermtState"].ToString();
                    FlxPurcIndex[i, 19] = dt.Rows[j]["PermtCountry"].ToString();
                    FlxPurcIndex[i, 20] = dt.Rows[j]["PermtPhoneNo"].ToString();
                    FlxPurcIndex[i, 21] = dt.Rows[j]["OT"].ToString();
                    FlxPurcIndex[i, 22] = dt.Rows[j]["LocationCode"].ToString();
                    FlxPurcIndex[i, 23] = dt.Rows[j]["OTDivisible"].ToString();
                    FlxPurcIndex[i, 24] = dt.Rows[j]["OTType"].ToString();
                    FlxPurcIndex[i, 25] = dt.Rows[j]["PANCardNo"].ToString();
                    FlxPurcIndex[i, 26] = dt.Rows[j]["UANNO"].ToString();
                    FlxPurcIndex[i, 27] = dt.Rows[j]["IDProfType"].ToString();
                    FlxPurcIndex[i, 28] = dt.Rows[j]["IDProfNo"].ToString();
                    FlxPurcIndex[i, 29] = dt.Rows[j]["BankName"].ToString();
                    FlxPurcIndex[i, 30] = dt.Rows[j]["BranchName"].ToString();
                    FlxPurcIndex[i, 31] = dt.Rows[j]["SalaryACNo"].ToString();
                    FlxPurcIndex[i, 32] = dt.Rows[j]["IFSCNo"].ToString();
                    FlxPurcIndex[i, 33] = dt.Rows[j]["MobileNo1"].ToString();

                    FlxPurcIndex[i, 34] = dt.Rows[j]["Qualification"].ToString();
                    FlxPurcIndex[i, 35] = dt.Rows[j]["University"].ToString();
                    FlxPurcIndex[i, 36] = dt.Rows[j]["Institution"].ToString();
                    FlxPurcIndex[i, 37] = dt.Rows[j]["YearOfPasing"].ToString();

                    FlxPurcIndex[i, 38] = SW.SWGet_Name("Salary", "Tbl_PayElementMapHt", "EmployeeCode", dt.Rows[j]["EmployeeCode"].ToString());

                    //Double decn1 = Convert.ToDouble(dt.Rows[j]["DecN1"].ToString());
                    //Double currmonth = Convert.ToDouble(dt.Rows[j]["CurrMonth"].ToString());
                    //sumdecn1 = sumdecn1 + decn1;
                    //sumcurrmonth = sumcurrmonth + currmonth;
                }
                //Txtdecn1.Text = SW.STRndFormatNo(sumdecn1, 2).ToString();
                //Txtcurrmonth.Text = SW.STRndFormatNo(sumcurrmonth, 2).ToString();
                //piAmt = Convert.ToDouble(sumcurrmonth) / Convert.ToDouble(sumdecn1) * 100;
                //Txtpiper.Text = SW.STRndFormatNo(piAmt, 2).ToString();
                SW.SWRowHeaderNoComp(FlxPurcIndex);
                FlxPurcIndex.AutoSizeCols();
            }
        }
        private void FlxFill()
        {
            //FlxPurcIndex.Cols.Count = 36;
            //FlxPurcIndex.Rows.Count = 1;
            //FlxPurcIndex.Clear();
            //FlxPurcIndex[0, 0] = "SLNO";
            //FlxPurcIndex[0, 1] = "Employee Category";
            //FlxPurcIndex[0, 2] = "Employee Type";
            //FlxPurcIndex[0, 3] = "Employee Code";
            //FlxPurcIndex[0, 4] = "Employee Name";
            //FlxPurcIndex[0, 5] = "Department Code";
            //FlxPurcIndex[0, 6] = "Department Name";
            //FlxPurcIndex[0, 7] = "Designation Code";
            //FlxPurcIndex[0, 8] = "Designation Name";
            //FlxPurcIndex[0, 9] = "Gender";
            //FlxPurcIndex[0, 10] = "Date Of Birth";
            //FlxPurcIndex[0, 11] = "Date Of Join";
            //FlxPurcIndex[0, 12] = "PFNo";
            //FlxPurcIndex[0, 13] = "ESINo";
            //FlxPurcIndex[0, 14] = "Swap Card No";
            //FlxPurcIndex[0, 15] = "Salary AC No";
            //FlxPurcIndex[0, 16] = "PermtAddress1";
            //FlxPurcIndex[0, 17] = "PermtAddress2";
            //FlxPurcIndex[0, 18] = "Permt City";
            //FlxPurcIndex[0, 19] = "Permt Pincode";
            //FlxPurcIndex[0, 20] = "Permt State";
            //FlxPurcIndex[0, 21] = "Permt Country";
            //FlxPurcIndex[0, 22] = "Permt Phone No";
            //FlxPurcIndex[0, 23] = "OT";
            //FlxPurcIndex[0, 24] = "Location Code";
            //FlxPurcIndex[0, 25] = "OT Divisible";
            //FlxPurcIndex[0, 26] = "OT Type";
            //FlxPurcIndex[0, 27] = "PAN Card No";
            //FlxPurcIndex[0, 28] = "UAN No";
            //FlxPurcIndex[0, 29] = "IdProof Type";
            //FlxPurcIndex[0, 30] = "Id Proof No";
            //FlxPurcIndex[0, 31] = "Bank Name";
            //FlxPurcIndex[0, 32] = "Branch Name";
            //FlxPurcIndex[0, 33] = "Salary A/c No";
            //FlxPurcIndex[0, 34] = "IFSC Code";
            //FlxPurcIndex[0, 35] = "Mobile No";

            FlxPurcIndex.Cols.Count = 39;
            FlxPurcIndex.Rows.Count = 1;
            FlxPurcIndex.Clear();
            FlxPurcIndex[0, 0] = "SLNO";
            FlxPurcIndex[0, 1] = "Employee Category";
            FlxPurcIndex[0, 2] = "Employee Type";
            FlxPurcIndex[0, 3] = "Employee Code";
            FlxPurcIndex[0, 4] = "Employee Name";
            FlxPurcIndex[0, 5] = "Department Name";
            FlxPurcIndex[0, 6] = "Designation Name";
            FlxPurcIndex[0, 7] = "Gender";
            FlxPurcIndex[0, 8] = "Date Of Birth";
            FlxPurcIndex[0, 9] = "Date Of Join";
            FlxPurcIndex[0, 10] = "PFNo";
            FlxPurcIndex[0, 11] = "ESINo";
            FlxPurcIndex[0, 12] = "Swap Card No";
            FlxPurcIndex[0, 13] = "Salary AC No";
            FlxPurcIndex[0, 14] = "PermtAddress1";
            FlxPurcIndex[0, 15] = "PermtAddress2";
            FlxPurcIndex[0, 16] = "Permt City";
            FlxPurcIndex[0, 17] = "Permt Pincode";
            FlxPurcIndex[0, 18] = "Permt State";
            FlxPurcIndex[0, 19] = "Permt Country";
            FlxPurcIndex[0, 20] = "Permt Phone No";
            FlxPurcIndex[0, 21] = "OT";
            FlxPurcIndex[0, 22] = "Location Code";
            FlxPurcIndex[0, 23] = "OT Divisible";
            FlxPurcIndex[0, 24] = "OT Type";
            FlxPurcIndex[0, 25] = "PAN Card No";
            FlxPurcIndex[0, 26] = "UAN No";
            FlxPurcIndex[0, 27] = "IdProof Type";
            FlxPurcIndex[0, 28] = "Id Proof No";
            FlxPurcIndex[0, 29] = "Bank Name";
            FlxPurcIndex[0, 30] = "Branch Name";
            FlxPurcIndex[0, 31] = "Salary A/c No";
            FlxPurcIndex[0, 32] = "IFSC Code";
            FlxPurcIndex[0, 33] = "Mobile No";

            FlxPurcIndex[0, 34] = "Qualification";
            FlxPurcIndex[0, 35] = "University Name";
            FlxPurcIndex[0, 36] = "Institution Name";
            FlxPurcIndex[0, 37] = "YearOfPasing";
            FlxPurcIndex[0, 38] = "CTC";
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                    //string str = "select distinct EmployeeCode,EmployeeName from Tbl_Employeemaster where 1=1 ";
                    string str = "select distinct SwapCardNo,EmployeeName from Tbl_Employeemaster where 1=1 ";
                   
                    if (TxtDeptCode.Text != "")
                        {
                            str = str + " " + "and" + " " + "DepartmentCode=" + "'" + TxtDeptCode.Text + "'";
                        }
                    if (CmbType.Text != "")
                        {
                            str = str + " " + "and" + " " + "EmployeeType=" + "'" + CmbType.Text + "'";
                        }

                    if (CmbCat.Text != "")
                        {
                            str = str + " " + "and" + " " + "EmployeeCategory=" + "'" + CmbCat.Text + "'";

                        }
                    SW.SWComSearch(str, "Employee", " SwapCardNo", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_Employeemaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Department":
                    string str1 = "select distinct a.DepartmentCode,b.DepartmentName  from Tbl_Employeemaster a,Tbl_Departmentmaster b where a.DepartmentCode=b.DepartmentCode";
                    String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
                    if (TxtEmpCode.Text != "")
                        {
                           // str1 = str1 + " " + "and" + " " + "a.EmployeeCode=" + "'" + TxtEmpCode.Text + "'";
                            str1 = str1 + " " + "and" + " " + "a.EmployeeCode=" + "'" + Employeecode + "'";
                        }
                    if (CmbType.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.EmployeeType=" + "'" + CmbType.Text + "'";
                        }

                    if (CmbCat.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "a.EmployeeCategory=" + "'" + CmbCat.Text + "'";

                        }
                    SW.SWComSearch(str1, "Department", " a.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_Employeemaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   // SW.SWComSearch("select distinct a.DepartmentCode,DepartmentName  from Tbl_Employeemaster a,Tbl_Departmentmaster b where 1=1 and a.DepartmentCode=b.DepartmentCode", "Department", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
            }
        }
        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMasterReport");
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
            CmbType.SelectedIndex = -1;
            CmbCat.SelectedIndex = -1;
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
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

        private void CmbType_Enter(object sender, EventArgs e)
        {
            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
           // dt = BL.EmployeeReport(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, "", CmbCat.Text, "Select1");
            dt = BL.EmployeeReport(Employeecode, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, "", CmbCat.Text, "Select1");
            if (dt.Rows.Count > 0)
            {
                CmbType.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbType.Items.Add(dt.Rows[i]["EmployeeType"].ToString());
                }
            }
        }

        private void CmbCat_Enter(object sender, EventArgs e)
        {
            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmpCode.Text);
           // dt = BL.EmployeeReport(TxtEmpCode.Text, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text,CmbType.Text, "", "Select2");
            dt = BL.EmployeeReport(Employeecode, TxtEmpName.Text, TxtDeptCode.Text, TxtDeptName.Text, CmbType.Text, "", "Select2");
            if (dt.Rows.Count > 0)
            {
                CmbCat.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbCat.Items.Add(dt.Rows[i]["EmployeeCategory"].ToString());
                }
            }
        }

      
    }
}
