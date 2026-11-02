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
    public partial class FrmEsiRpt : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmEsiRpt()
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
                   // Str = "Select distinct b.EmployeeCode,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                    Str = "Select distinct b.SwapCardNo,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode  and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                 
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
                //    SW.SWComSearch("Select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster", "Department", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    //int MonthNo = CmbMonth.SelectedIndex + 1;
                    //string Year = Convert.ToString(TxtYear.Text);

                    //DataTable DtDept = new DataTable();
                    //DtDept = BL.SelectSalaryProcessRpt(TxtDeptCode.Text, CmbMonth.Text, TxtYear.Text, "SelectDeptWise", "", "","","","");
                    //if (DtDept.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < DtDept.Rows.Count; i++)
                    //    {
                    //        c1FlexGrid1.Rows.Add();
                    //        c1FlexGrid1[i + 1, 1] = DtDept.Rows[i]["EmployeeCode"].ToString();
                    //        c1FlexGrid1[i + 1, 2] = DtDept.Rows[i]["EmployeeName"].ToString();
                    //        c1FlexGrid1[i + 1, 3] = DtDept.Rows[i]["ESINo"].ToString();
                    //        c1FlexGrid1[i + 1, 4] = DtDept.Rows[i]["Days"].ToString();
                    //        c1FlexGrid1[i + 1, 5] = DtDept.Rows[i]["ESIGross"].ToString();
                    //        c1FlexGrid1[i + 1, 6] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 5]) * 1.75 / 100));
                    //        c1FlexGrid1[i + 1, 7] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 5]) * 4.75 / 100));
                    //        c1FlexGrid1[i + 1, 8] = Convert.ToDouble(c1FlexGrid1[i + 1, 6]) + Convert.ToDouble(c1FlexGrid1[i + 1, 7]);
                    //    }
                    //}
                    //SW.SWRowHeaderNocomp(c1FlexGrid1);
                    //c1FlexGrid1.AutoSizeCols();
                    //c1FlexGrid1.Subtotal(AggregateEnum.Clear);
                    //for (int c = 4; c < c1FlexGrid1.Cols.Count; c++)
                    //{
                    //    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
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
            if ( TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
            TxtYear.Text =Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
        }

        private void FrmEsiRpt_Load(object sender, EventArgs e)
        {
            c1FlexGrid1[0, 1] = "Employee Code";
            c1FlexGrid1[0, 2] = "Employee Name";
            c1FlexGrid1[0, 3] = "ESI No";
            c1FlexGrid1[0, 4] = "Worked Days";
            c1FlexGrid1[0, 5] = "ESI GRoss";
            c1FlexGrid1[0, 6] = "Employee Contribution";
            c1FlexGrid1[0, 7] = "Employer Contribution";
            c1FlexGrid1[0, 8] = "Total";
            TxtDeptCode.Visible = false;
            TxtDeptName.Visible = false;
            label1.Visible = false;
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

        private void FrmEsiRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbMonth.Text == "")
            {
                MessageBox.Show("Month should not be empty");
                return;
            }

            if (TxtYear.Text == "")
            {
                MessageBox.Show("Year should not be empty");
                return;
            }
            //con = SW.SwotConnection();
            //con.Open();
            //string qry1 = "Delete from Tbl_WorkDaysRpt";
            //SqlCommand cmd = new SqlCommand(qry1, con);
            //cmd.ExecuteNonQuery();
            //con.Close();
            //String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
            c1FlexGrid1.Cols.Frozen = 2;
            c1FlexGrid1.Rows.Count = 1;
            c1FlexGrid1.Cols.Count = 13;
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;

            //DataTable dtemp = new DataTable();
            //dtemp = BL.SelectEmployeeMaster("", "", "Fill");
            //if (dtemp.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dtemp.Rows.Count; i++)
            //    {
            //        string Empcode = dtemp.Rows[i]["EmployeeCode"].ToString();
            //        DataTable dt = new DataTable();
            //        dt = BL.SelectEsi(Empcode, month, TxtYear.Text, "Esic");
            //    }
            //}
            c1FlexGrid1[0, 1] = "Employee Code";
            c1FlexGrid1[0, 2] = "Employee Name";
            c1FlexGrid1[0, 3] = "ESI No";
            c1FlexGrid1[0, 4] = "Worked Days";
            c1FlexGrid1[0, 5] = "Total GRoss";
            c1FlexGrid1[0, 6] = "OT Amount";
            c1FlexGrid1[0, 7] = "ESI GRoss";
            c1FlexGrid1[0, 8] = "Employee Contribution";
            c1FlexGrid1[0, 9] = "Employer Contribution";
            c1FlexGrid1[0, 10] = "Total";
            c1FlexGrid1[0, 11] = "Reason Code for Zero workings days";
            c1FlexGrid1[0, 12] = "Last Working Day";
            DataTable dtFill = new DataTable();
            dtFill.Rows.Clear();

            //if (comboBox1.Text == "All")
            //{
            dtFill = BL.SelectSalaryProcessRpt(TxtDeptCode.Text, CmbMonth.Text, TxtYear.Text, "ESIREPORT", TxtDeptCode.Text, "", CmbEmpcat.Text, (CmbMonth.SelectedIndex + 1).ToString(), TxtContractCode.Text,TxtEmployeeCode.Text);
                if (dtFill.Rows.Count > 0)
                {
                    for (int i = 0; i < dtFill.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                       // c1FlexGrid1[i+1, 1]=dtFill.Rows[i]["EmployeeCode"].ToString();
                        c1FlexGrid1[i + 1, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dtFill.Rows[i]["EmployeeCode"].ToString());
                        c1FlexGrid1[i + 1, 2] = dtFill.Rows[i]["EmployeeName"].ToString();
                        c1FlexGrid1[i + 1, 3] = dtFill.Rows[i]["ESINo"].ToString();
                        c1FlexGrid1[i + 1, 4] = dtFill.Rows[i]["WorkedDays"].ToString();
                        c1FlexGrid1[i + 1, 5] = dtFill.Rows[i]["EarningsAmount"].ToString();
                        c1FlexGrid1[i + 1, 6] = dtFill.Rows[i]["OTAmount"].ToString();
                        c1FlexGrid1[i + 1, 7] = dtFill.Rows[i]["TotalAmount"].ToString();
                        c1FlexGrid1[i + 1, 8] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 7]) * 1.75 / 100));
                        c1FlexGrid1[i + 1, 9] = Math.Ceiling((Convert.ToDouble(c1FlexGrid1[i + 1, 7]) * 4.75 / 100));
                        c1FlexGrid1[i + 1, 10]= Convert.ToDouble(c1FlexGrid1[i + 1, 8]) + Convert.ToDouble(c1FlexGrid1[i + 1, 9]);
                        c1FlexGrid1[i + 1, 5] = dtFill.Rows[i]["EarningsAmount"].ToString();
                        if (Convert.ToDouble(dtFill.Rows[i]["WorkedDays"]) == 0)
                        {
                            if (Convert.ToString(dtFill.Rows[i]["DateOfResign"]) != "")
                            {
                                if (Convert.ToString(dtFill.Rows[i]["DateOfResign"]) != "01/01/1900 00:00:00")
                                {
                                    c1FlexGrid1[i + 1, 11] = "2";
                                    c1FlexGrid1[i + 1, 12] = Convert.ToDateTime(dtFill.Rows[i]["DateOfResign"]).ToString("dd/MM/yyyy");
                                }
                            }
                            else
                            {
                                c1FlexGrid1[i + 1, 11] = "1";
                            }
                        }
                    }
                    c1FlexGrid1.Subtotal(AggregateEnum.Clear);
                    for (int c = 4; c < c1FlexGrid1.Cols.Count - 2; c++)
                    {
                        c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
            //}
           

           
            c1FlexGrid1.AutoSizeCols();
            SW.SWRowHeaderNocomp(c1FlexGrid1);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            SW.SWCntrlsClear(this);
            comboBox1.SelectedIndex = 0;
            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            CmbEmpcat.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }

        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("ContractWorker");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("EmployeeCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EsiRpt");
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
    }
}
