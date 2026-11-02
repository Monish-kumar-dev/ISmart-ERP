using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class FrmPFRpt : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmPFRpt()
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
        private void FrmPFRpt_Load(object sender, EventArgs e)
        {
            CmbPrint.SelectedIndex = 0;
            comboBox1.SelectedIndex = 0;
            TxtDeptCode.Visible = false;
            TxtDeptName.Visible = false;
            label1.Visible = false;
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
                    string Str = "Select distinct c.DepartmentCode,c.DepartmentName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_DepartmentMaster c  WHERE b.DepartmentCode=c.DepartmentCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";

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
                    Str = "Select distinct c.ContractCode,c.VendorCode,c.VendorName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_ContractWorker c  WHERE b.ContractCode=c.ContractCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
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
                    //Str = "Select distinct b.EmployeeCode,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                    Str = "Select distinct b.SwapCardNo,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                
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

                //case "Department":
                //    SW.SWComSearch("Select distinct a.DepartmentCode,DepartmentName from tbl_SalaryProcess a, Tbl_DepartmentMaster b  WHERE a.DepartmentCode=b.DepartmentCode", "Department", "a.DepartmentCode", "DepartmentName", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;

                //case "ContractWorker":
                //    SW.SWComSearch("select ContractCode,VendorCode,VendorName from Tbl_ContractWorker", "ContractWorker", "ContractCode", "VendorCode", this, "where", "Contract Code", "Vendor Code", "Asc", "VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;

                //case "EmployeeCode":
                //    SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName from tbl_Employeemaster a,Tbl_SalaryProcessCheck b where a.EmployeeCode=b.EmployeeCode and b.PMonth='" + CmbMonth.Text + "' and  b.PYear='" + TxtYear.Text + "'", "EmployeeCode", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Department":
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    c1FlexGrid1.Rows.Count = 1;
                    int MonthNo = CmbMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);

                    //DataTable DtDept = new DataTable();
                    //DtDept = BL.SelectSalaryProcessRpt(TxtDeptCode.Text, CmbMonth.Text, TxtYear.Text, "SelectPFWDeptWise", "", "", "", "","");
                    //if (DtDept.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < DtDept.Rows.Count; i++)
                    //    {
                    //        c1FlexGrid1.Rows.Add();
                    //        c1FlexGrid1[i + 1, 1] = DtDept.Rows[i]["EmployeeCode"].ToString();
                    //        c1FlexGrid1[i + 1, 2] = DtDept.Rows[i]["EmployeeName"].ToString();
                    //        c1FlexGrid1[i + 1, 3] = DtDept.Rows[i]["PFNo"].ToString();
                    //        c1FlexGrid1[i + 1, 4] = DtDept.Rows[i]["PFWages"].ToString();

                    //        if (Convert.ToInt32(DtDept.Rows[i]["Age"]) < 58)
                    //        {
                    //            if (Convert.ToDouble(DtDept.Rows[i]["PFWages"]) >= 6500)
                    //            {
                    //                c1FlexGrid1[i + 1, 5] = 6500.00;
                    //            }
                    //            else
                    //            {
                    //                c1FlexGrid1[i + 1, 5] = DtDept.Rows[i]["PFWages"].ToString();
                    //            }
                    //        }
                    //        else
                    //        {
                    //            c1FlexGrid1[i + 1, 5] = 0.00;
                    //        }
                    //        if (Convert.ToDouble(DtDept.Rows[i]["PFWages"]) >= 6500)
                    //        {
                    //            c1FlexGrid1[i + 1, 6] = 6500.00;
                    //        }
                    //        else
                    //        {
                    //            c1FlexGrid1[i + 1, 6] = Convert.ToDouble(DtDept.Rows[i]["PFWages"]);
                    //        }
                    //        c1FlexGrid1[i + 1, 7] = DtDept.Rows[i]["PFDed"].ToString();
                    //        c1FlexGrid1[i + 1, 8] = "";
                    //        c1FlexGrid1[i + 1, 9] = DtDept.Rows[i]["PFDed"].ToString();
                    //        c1FlexGrid1[i + 1, 9] = Math.Ceiling(Convert.ToDouble(DtDept.Rows[i]["PFDed"]));
                    //        c1FlexGrid1[i + 1, 10] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 5]) * (8.33 / 100));
                    //        c1FlexGrid1[i + 1, 11] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 7]) - Convert.ToDouble(c1FlexGrid1[i + 1, 10]));
                    //        c1FlexGrid1[i + 1, 12] = Math.Ceiling((Convert.ToDouble(DtDept.Rows[i]["PFWages"]) * (1.10 / 100)));
                    //        c1FlexGrid1[i + 1, 13] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.50 / 100)));
                    //        c1FlexGrid1[i + 1, 14] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.01 / 100)));
                    //        c1FlexGrid1[i + 1, 15] = Math.Round(Convert.ToDouble(c1FlexGrid1[i + 1, 9]) + Convert.ToDouble(c1FlexGrid1[i + 1, 10]) + Convert.ToDouble(c1FlexGrid1[i + 1, 11]) + Convert.ToDouble(c1FlexGrid1[i + 1, 12]) + Convert.ToDouble(c1FlexGrid1[i + 1, 13]) + Convert.ToDouble(c1FlexGrid1[i + 1, 14]));
                    //        c1FlexGrid1[i + 1, 16] = DtDept.Rows[i]["Days"].ToString();
                    //        c1FlexGrid1[i + 1, 17] = Convert.ToDateTime(DtDept.Rows[i]["DateOfBirth"]).ToString("dd/MM/yyyy");
                    //        c1FlexGrid1[i + 1, 18] = Convert.ToDateTime(DtDept.Rows[i]["CurrentDate"]).ToString("dd/MM/yyyy");
                    //        c1FlexGrid1[i + 1, 19] = DtDept.Rows[i]["AGE"].ToString();
                    //    }
                    //}
                    //c1FlexGrid1.AutoSizeCols();
                    //SW.SWRowHeaderNocomp(c1FlexGrid1);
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

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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
                        if (TxtYear.Text != "" && CmbMonth.Text != "")
                        {
                            Callsearch("Department");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            CmbMonth.SelectedIndex = -1;
            comboBox1.SelectedIndex = -1;
            SW.SWCntrlsClear(this);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                string qry1 = "Delete from Tbl_Dates";
                SqlCommand cmd = new SqlCommand(qry1, con);
                cmd.ExecuteNonQuery();
                con.Close();
                c1FlexGrid1.Cols.Frozen = 2;
                c1FlexGrid1.Rows.Count = 1;
                DataTable dtemp = new DataTable();
                dtemp = BL.SelectEmployeeMaster("", "", "ShowFill");
                if (dtemp.Rows.Count > 0)
                {
                    for (int i = 0; i < dtemp.Rows.Count; i++)
                    {
                        string Empcode = dtemp.Rows[i]["EmployeeCode"].ToString();
                        DataTable dt = new DataTable();
                        String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
                        dt = BL.SelectEsi(Empcode, month, TxtYear.Text, "PfWorking");
                    }
                }
                c1FlexGrid1.Cols.Count = 23;
                c1FlexGrid1[0, 1] = "Employee Code";
                c1FlexGrid1[0, 2] = "Employee Name";
                c1FlexGrid1[0, 3] = "PF No";
                c1FlexGrid1[0, 4] = "PF Wages";
                c1FlexGrid1[0, 5] = "Pension Wages";
                c1FlexGrid1[0, 6] = "EDLI Wages";
                c1FlexGrid1[0, 7] = "Employee PF";
                c1FlexGrid1[0, 8] = "VPF";
                c1FlexGrid1[0, 9] = "Total";
                c1FlexGrid1[0, 10] = "EPS(8.33%)";
                c1FlexGrid1[0, 11] = "EPF(3.67%)";
                c1FlexGrid1[0, 12] = "Admin(1.10%)";
                c1FlexGrid1[0, 13] = "EDLI(0.05%)";
                c1FlexGrid1[0, 14] = "EDLI Admin(0.01%)";
                c1FlexGrid1[0, 15] = "Total";
                c1FlexGrid1[0, 16] = "LOP";
                c1FlexGrid1[0, 17] = "DOB";
                c1FlexGrid1[0, 18] = "Month";
                c1FlexGrid1[0, 19] = "AGE";
                c1FlexGrid1[0, 20] = "Gender";
                c1FlexGrid1[0, 21] = "Fathers/Husband Name";
                c1FlexGrid1[0, 22] = "Relationship with the Member";

                DataTable dtFill = new DataTable();
                dtFill.Rows.Clear();

                if (comboBox1.Text == "All")
                {
                    dtFill = BL.SelectSalaryProcessRpt(TxtDeptCode.Text, CmbMonth.Text, TxtYear.Text, "SelectPFWAll", TxtDeptCode.Text, "SelectPFWAll", CmbEmpcat.Text, "", TxtContractCode.Text,TxtEmployeeCode.Text); 

                    if (dtFill.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtFill.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                           // c1FlexGrid1[i + 1, 1] = dtFill.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[i + 1, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dtFill.Rows[i]["EmployeeCode"].ToString());

                            c1FlexGrid1[i + 1, 2] = dtFill.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[i + 1, 3] = dtFill.Rows[i]["PFNo"].ToString();
                            c1FlexGrid1[i + 1, 4] = dtFill.Rows[i]["PFWages"].ToString();

                            if (Convert.ToInt32(dtFill.Rows[i]["Age"]) < 58)
                            {
                                if (Convert.ToDouble(dtFill.Rows[i]["PFWages"]) >= 15000)
                                {
                                    c1FlexGrid1[i + 1, 5] = 15000.00;
                                }
                                else
                                {
                                    c1FlexGrid1[i + 1, 5] = Convert.ToDouble(dtFill.Rows[i]["PFWages"]);
                                }
                            }
                            else
                            {
                                c1FlexGrid1[i + 1, 5] = 0.00;
                            }
                            if (Convert.ToDouble(dtFill.Rows[i]["PFWages"]) >= 15000)
                            {
                                c1FlexGrid1[i + 1, 6] = 15000.00;
                            }
                            else
                            {
                                c1FlexGrid1[i + 1, 6] = Convert.ToDouble(dtFill.Rows[i]["PFWages"]);
                            }
                            c1FlexGrid1[i + 1, 7] = Convert.ToDouble(dtFill.Rows[i]["PFDed"]);
                            c1FlexGrid1[i + 1, 8] = "";
                            c1FlexGrid1[i + 1, 9] = Math.Ceiling(Convert.ToDouble(dtFill.Rows[i]["PFDed"]));
                            c1FlexGrid1[i + 1, 10] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 5]) * (8.33 / 100));
                            c1FlexGrid1[i + 1, 11] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 7]) - Convert.ToDouble(c1FlexGrid1[i + 1, 10]));
                            c1FlexGrid1[i + 1, 12] = Math.Ceiling((Convert.ToDouble(dtFill.Rows[i]["PFWages"]) * (1.10 / 100)));
                            c1FlexGrid1[i + 1, 13] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.50 / 100)));
                            c1FlexGrid1[i + 1, 14] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.01 / 100)));
                            c1FlexGrid1[i + 1, 15] = (Convert.ToDouble(c1FlexGrid1[i + 1, 9]) + Convert.ToDouble(c1FlexGrid1[i + 1, 10]) + Convert.ToDouble(c1FlexGrid1[i + 1, 11]) + Convert.ToDouble(c1FlexGrid1[i + 1, 12]) + Convert.ToDouble(c1FlexGrid1[i + 1, 13]) + Convert.ToDouble(c1FlexGrid1[i + 1, 14]));
                            c1FlexGrid1[i + 1, 16] = dtFill.Rows[i]["Days"].ToString();
                            c1FlexGrid1[i + 1, 17] = Convert.ToDateTime(dtFill.Rows[i]["DateOfBirth"]).ToString("dd/MM/yyyy");
                            c1FlexGrid1[i + 1, 18] = Convert.ToDateTime(dtFill.Rows[i]["CurrentDate"]).ToString("dd/MM/yyyy");
                            c1FlexGrid1[i + 1, 19] = dtFill.Rows[i]["AGE"].ToString();
                            c1FlexGrid1[i + 1, 20] = dtFill.Rows[i]["Gender"].ToString();
                            c1FlexGrid1[i + 1, 21] = dtFill.Rows[i]["SpouseName"].ToString();
                            c1FlexGrid1[i + 1, 22] = dtFill.Rows[i]["FatherOrHusband"].ToString();
                        }
                    }
                }
                else
                {
                    DataTable DtDept = new DataTable();
                    DtDept = BL.SelectSalaryProcessRpt(TxtDeptCode.Text, CmbMonth.Text, TxtYear.Text, "SelectPFWAll ", TxtDeptCode.Text, "SelectPFWDeptWise", CmbEmpcat.Text, "", TxtContractCode.Text, TxtEmployeeCode.Text);  
                    if (DtDept.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDept.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i + 1, 1] = DtDept.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[i + 1, 2] = DtDept.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[i + 1, 3] = DtDept.Rows[i]["PFNo"].ToString();
                            c1FlexGrid1[i + 1, 4] = DtDept.Rows[i]["PFWages"].ToString();

                            if (Convert.ToInt32(DtDept.Rows[i]["Age"]) < 58)
                            {
                                if (Convert.ToDouble(DtDept.Rows[i]["PFWages"]) >= 15000)
                                {
                                    c1FlexGrid1[i + 1, 5] = 15000.00;
                                }
                                else
                                {
                                    c1FlexGrid1[i + 1, 5] = DtDept.Rows[i]["PFWages"].ToString();
                                }
                            }
                            else
                            {
                                c1FlexGrid1[i + 1, 5] = 0.00;
                            }
                            if (Convert.ToDouble(DtDept.Rows[i]["PFWages"]) >= 15000)
                            {
                                c1FlexGrid1[i + 1, 6] = 15000.00;
                            }
                            else
                            {
                                c1FlexGrid1[i + 1, 6] = Convert.ToDouble(DtDept.Rows[i]["PFWages"]);
                            }
                            c1FlexGrid1[i + 1, 7] = DtDept.Rows[i]["PFDed"].ToString();
                            c1FlexGrid1[i + 1, 8] = "";
                            c1FlexGrid1[i + 1, 9] = Math.Ceiling(Convert.ToDouble(DtDept.Rows[i]["PFDed"]));
                            c1FlexGrid1[i + 1, 10] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 5]) * (8.33 / 100));
                            c1FlexGrid1[i + 1, 11] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 7]) - Convert.ToDouble(c1FlexGrid1[i + 1, 10]));
                            c1FlexGrid1[i + 1, 12] = Math.Ceiling((Convert.ToDouble(DtDept.Rows[i]["PFWages"]) * (1.10 / 100)));
                            c1FlexGrid1[i + 1, 13] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.50 / 100)));
                            c1FlexGrid1[i + 1, 14] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 6]) * (0.01 / 100)));
                            c1FlexGrid1[i + 1, 15] = Math.Ceiling(Convert.ToDouble(c1FlexGrid1[i + 1, 9]) + Convert.ToDouble(c1FlexGrid1[i + 1, 10]) + Convert.ToDouble(c1FlexGrid1[i + 1, 11]) + Convert.ToDouble(c1FlexGrid1[i + 1, 12]) + Convert.ToDouble(c1FlexGrid1[i + 1, 13]) + Convert.ToDouble(c1FlexGrid1[i + 1, 14]));
                            c1FlexGrid1[i + 1, 16] = DtDept.Rows[i]["Days"].ToString();
                            c1FlexGrid1[i + 1, 17] = Convert.ToDateTime(DtDept.Rows[i]["DateOfBirth"]).ToString("dd/MM/yyyy");
                            c1FlexGrid1[i + 1, 18] = Convert.ToDateTime(DtDept.Rows[i]["CurrentDate"]).ToString("dd/MM/yyyy");
                            c1FlexGrid1[i + 1, 19] = DtDept.Rows[i]["AGE"].ToString();
                            c1FlexGrid1[i + 1, 20] = DtDept.Rows[i]["Gender"].ToString();
                            c1FlexGrid1[i + 1, 21] = DtDept.Rows[i]["SpouseName"].ToString();
                            c1FlexGrid1[i + 1, 22] = DtDept.Rows[i]["FatherOrHusband"].ToString();
                        }
                    }
                }

                c1FlexGrid1.Subtotal(AggregateEnum.Clear);
                for (int c = 4; c < c1FlexGrid1.Cols.Count - 4; c++)
                {
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;

                    if (c == 14)
                    {
                        if (Convert.ToString(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14]) != "EDLI Admin(0.01%)")
                        {
                            if (Convert.ToDouble(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14]) < 200)
                            {
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14] = 200;
                            }
                        }
                    }
                }

                c1FlexGrid1.AutoSizeCols();
                SW.SWRowHeaderNocomp(c1FlexGrid1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox1.Text == "DepartmentWise")
            {
                TxtDeptCode.Visible = true;
                TxtDeptName.Visible = true;
                label1.Visible = true;
            }
            else
            {
                TxtDeptCode.Visible = false;
                TxtDeptName.Visible = false;
                label1.Visible = false;
            }
        }

        private void FrmPFRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                }
                e.Cancel = true;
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

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void LblS3_Click(object sender, EventArgs e)
        {

        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("ContractWorker");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Month and Year should not be empty");
            }
        }

        private void TxtContractCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("ContractWorker");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("EmployeeCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("EmployeeCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("EmployeeCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PFRpt");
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

        private void CmbEmpcat_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
        }

        private void CmbMonth_SelectedIndexChanged_1(object sender, EventArgs e)
        {
       
            TxtYear.Text =Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
       
        }

    }
}
