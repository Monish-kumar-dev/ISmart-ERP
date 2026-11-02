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
using System.Windows.Forms.DataVisualization.Charting;


namespace SWOT_MFG
{
    public partial class PunchReport : Form
    {
        Blayer bl = new Blayer();
        DataTable dt = new DataTable();
        SqlConnection con;
        SWOTCommon SW = new SWOTCommon();
        SqlCommand cmd;
        public PunchReport()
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
                SqlDataReader TheReader;
                SqlCommand cmd;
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
                //case "Department":
                //    string Str = "";

                //    Str = "select distinct a.DepartmentCode,b.DepartmentName  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode ";

                //    if (TxtEmpType.Text != "")
                //    {
                //        Str += "and a.EmployeeType='" + TxtEmpType.Text + "'";
                //    }
                //    if (CmbEmpcat.Text != "")
                //    {
                //        Str += "and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                //    }
                //    if (TxtContractCode.Text != "")
                //    {
                //        Str += "and a.ContractCode='" + TxtContractCode.Text + "'";
                //    }
                //    SW.SWComSearch(Str, "Department", "a.DepartmentCode", "b.DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;


                case "Department":


                    string Str = "";
                    if (CmbFirstType.Text == "Late Coming")
                    {
                        Str = "select distinct a.EmployeeCode,A.EmployeeName  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode  and CONVERT(time,FirstInTime,103)>CONVERT(time,d.StartTime,103) and c.EmployeeCode=a.EmployeeCode";
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }

                        if (TxtContractCode.Text != "")
                        {
                            Str += " and a.ContractCode='" + TxtContractCode.Text + "'";
                        }
                        if (CmbEmpcat.Text != "")
                        {
                            Str += " and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                        }
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }
                        if (TxtYear.Text != "")
                        {
                            Str += " and YEAR(AttendanceDate)='" + TxtYear.Text + "'";
                        }
                        if (Convert.ToString(CmbMonth.SelectedIndex) != "")
                        {
                            Str += " and MONTH(AttendanceDate)='" + Convert.ToString(CmbMonth.SelectedIndex) + "'";
                        }
                        SW.SWComSearch(Str, "Department", "a.EmployeeCode", "A.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbFirstType.Text == "Attendance Register")
                    {
                        Str = "select distinct a.EmployeeCode,A.EmployeeName  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode   and c.EmployeeCode=a.EmployeeCode";
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }

                        if (TxtContractCode.Text != "")
                        {
                            Str += " and a.ContractCode='" + TxtContractCode.Text + "'";
                        }
                        if (CmbEmpcat.Text != "")
                        {
                            Str += " and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                        }
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }
                        if (TxtYear.Text != "")
                        {
                            Str += " and YEAR(AttendanceDate)='" + TxtYear.Text + "'";
                        }
                        if (Convert.ToString(CmbMonth.SelectedIndex) != "")
                        {
                            Str += " and MONTH(AttendanceDate)='" + Convert.ToString(CmbMonth.SelectedIndex) + "'";
                        }
                        SW.SWComSearch(Str, "Department", "a.EmployeeCode", "A.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else  if (CmbFirstType.Text == "Early Out")
                    {
                        Str = "select distinct a.EmployeeCode,A.EmployeeName from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode  and CONVERT(time,LastOutTime,103)<CONVERT(time,d.EndTime,103) and c.EmployeeCode=a.EmployeeCode";
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }

                        if (TxtContractCode.Text != "")
                        {
                            Str += " and a.ContractCode='" + TxtContractCode.Text + "'";
                        }
                        if (CmbEmpcat.Text != "")
                        {
                            Str += " and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                        }
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }
                        if (TxtYear.Text != "")
                        {
                            Str += " and YEAR(AttendanceDate)='" + TxtYear.Text + "'";
                        }
                        if (Convert.ToString(CmbMonth.SelectedIndex) != "")
                        {
                            Str += " and MONTH(AttendanceDate)='" + Convert.ToString(CmbMonth.SelectedIndex) + "'";
                        }
                        SW.SWComSearch(Str, "Department", "a.EmployeeCode", "A.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbFirstType.Text == "Permission Details")
                    {
                          Str = "select distinct c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode and a.RequestDate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy") + "'";
                       // Str = "select distinct c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode and a.RequestDate between '" + TxtDate.Text + "'' and '" + TxtDate.Text + "''";
                        if (TxtEmpType.Text != "")
                        {
                            Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        }

                        SW.SWComSearch(Str, "Department", "c.DepartmentCode", "c.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbFirstType.Text == "PresentEmpDetails")
                    {
                        //Str = "select c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode";
                        Str = " select distinct b.DepartmentCode,b.DepartmentName from Tbl_Attendance A,Tbl_DepartmentMaster b,Tbl_EmployeeMaster C where a.EmployeeCode=c.EmployeeCode and b.DepartmentCode=c.DepartmentCode and a.AttendanceStatus='Present'  and a.AttendanceDate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(Str, "Department", "b.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbFirstType.Text == "Leave details")
                    {
                        //Str = "select c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode";
                        Str = " select distinct b.DepartmentCode,b.DepartmentName from Tbl_Attendance A,Tbl_DepartmentMaster b,Tbl_EmployeeMaster C where a.EmployeeCode=c.EmployeeCode and b.DepartmentCode=c.DepartmentCode and a.AttendanceStatus!='Present'   and a.AttendanceDate between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(Str, "Department", "b.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }

                    else if (CmbFirstType.Text == "Punch Missing")
                    {
                        Str = "select a.DepartmentCode,a.DepartmentName from ViwPunchMissing a where a.FirstInTime between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy") + "'";
                        // Str = "select distinct c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode and a.RequestDate between '" + TxtDate.Text + "'' and '" + TxtDate.Text + "''";
                        //if (TxtEmpType.Text != "")
                        //{
                        //    Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        //}

                        SW.SWComSearch(Str, "Department", "a.DepartmentCode", "a.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }

                    else if (CmbFirstType.Text == "Un-PunchDetails")
                    {
                        Str = "select a.DepartmentCode,a.DepartmentName from ViwPunchMissing a where a.FirstInTime between '" + Convert.ToDateTime(TxtFromDt.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy") + "'";
                        // Str = "select distinct c.DepartmentCode,c.DepartmentName from Tbl_PermissionRequest A,Tbl_DesignationMaster B,Tbl_DepartmentMaster c Where A.DesignationCode=b.DesignationCode and b.DepartmentCode= c.DepartmentCode and a.RequestDate between '" + TxtDate.Text + "'' and '" + TxtDate.Text + "''";
                        //if (TxtEmpType.Text != "")
                        //{
                        //    Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                        //}

                        SW.SWComSearch(Str, "Department", "a.DepartmentCode", "a.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }

                     break;


                case "Employee":


                    //Str = "select distinct a.EmployeeCode,a.EmployeeName from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode ";

                    //if (TxtEmpType.Text != "")
                    //{
                    //    Str += "and a.EmployeeType='" + TxtEmpType.Text + "'";
                    //}
                    //if (CmbEmpcat.Text != "")
                    //{
                    //    Str += "and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    //}
                    //if (TxtContractCode.Text != "")
                    //{
                    //    Str += "and a.ContractCode='" + TxtContractCode.Text + "'";
                    //}
                    //SW.SWComSearch(Str, "Employee", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                   // Str = "select distinct a.EmployeeCode,a.EmployeeName  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode  and CONVERT(time,FirstInTime,103)>CONVERT(time,d.StartTime,103) and c.EmployeeCode=a.EmployeeCode";
                    Str = "select distinct a.EmployeeCode,a.EmployeeName  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode  and c.EmployeeCode=a.EmployeeCode";

                    if (TxtEmpType.Text != "")
                    {
                        Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += " and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    if (TxtContractCode.Text != "")
                    {
                        Str += " and a.ContractCode='" + TxtContractCode.Text + "'";
                    }
                    if (TxtYear.Text != "")
                    {
                        Str += " and YEAR(AttendanceDate)='" + TxtYear.Text + "'";
                    }
                    //if (Convert.ToString(CmbMonth.SelectedIndex ) != "")
                    //{
                    //    Str += " and MONTH(AttendanceDate)='" + Convert.ToString(CmbMonth.SelectedIndex) + "'";
                    //}
                    SW.SWComSearch(Str, "Employee", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                   
                    
                    break;

                case "ContractWorker":

                    Str = "select distinct c.ContractCode,c.VendorCode,c.VendorName from Tbl_EmployeeMaster a,Tbl_ContractWorker c where  a.ContractCode=c.ContractCode ";

                    if (TxtEmpType.Text != "")
                    {
                        Str += "and a.EmployeeType='" + TxtEmpType.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    if (TxtDeptCode.Text != "")
                    {
                        Str += "and a.DepartmentCode='" + TxtDeptCode.Text + "'";
                    }
                    SW.SWComSearch(Str, "ContractWorker", "c.ContractCode", "c.VendorCode", this, "where", "Contract Code", "Vendor Code", "Asc", "c.VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EmpType":
                    //Str = "select distinct a.EmployeeType from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode ";

                    //if (TxtDeptCode.Text != "")
                    //{
                    //    Str += "and a.DepartmentCode='" + TxtDeptCode.Text + "'";
                    //}
                    //if (CmbEmpcat.Text != "")
                    //{
                    //    Str += "and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    //}
                    //if (TxtContractCode.Text != "")
                    //{
                    //    Str += "and a.ContractCode='" + TxtContractCode.Text + "'";
                    //}
                    //SW.SWComSearch(Str, "EmpType", "a.EmployeeType", "", this, "where", "Employee Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //break;


                    Str = "select distinct a.EmployeeType  from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Attendance c,Tbl_Shift d  where a.DepartmentCode=b.DepartmentCode and  a.ShiftCode=d.ShiftCode  and CONVERT(time,FirstInTime,103)>CONVERT(time,d.StartTime,103) and c.EmployeeCode=a.EmployeeCode";

                    if (TxtDeptCode.Text != "")
                    {
                        Str += " and a.DepartmentCode='" + TxtDeptCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += " and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    if (TxtContractCode.Text != "")
                    {
                        Str += " and a.ContractCode='" + TxtContractCode.Text + "'";
                    }
                    if (TxtEmpType.Text != "")
                    {
                        Str += " and a.EmployeeType='" + TxtEmpType.Text + "'";
                    }
                    if (TxtYear.Text != "")
                    {
                        Str += " and YEAR(AttendanceDate)='" + TxtYear.Text + "'";
                    }
                    if (Convert.ToString(CmbMonth.SelectedIndex + 1) != "")
                    {
                        Str += " and MONTH(AttendanceDate)='" + Convert.ToString(CmbMonth.SelectedIndex + 1) + "'";
                    }
                    SW.SWComSearch(Str, "EmpType", "a.EmployeeType", "", this, "where", "Employee Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    break;

                //case "Shift":
                //    Str = "select distinct a.EmployeeType from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode ";

                //    if (TxtDeptCode.Text != "")
                //    {
                //        Str += "and a.DepartmentCode='" + TxtDeptCode.Text + "'";
                //    }
                //    if (CmbEmpcat.Text != "")
                //    {
                //        Str += "and a.EmployeeCategory='" + CmbEmpcat.Text + "'";
                //    }
                //    if (TxtContractCode.Text != "")
                //    {
                //        Str += "and a.ContractCode='" + TxtContractCode.Text + "'";
                //    }
                //    SW.SWComSearch(Str, "EmpType", "a.EmployeeType", "", this, "where", "Employee Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                //    break;
            }
        }

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
            //if (CmbDepartment.Text == "DepartmentWise")
            //{
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                FrmV.ShowDialog(this);
            //}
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
                        //if (CmbDepartment.Text == "DepartmentWise")
                        //{
                            Callsearch("Department");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                            FrmV.ShowDialog(this);
                        //}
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
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //if (CmbDepartment.Text == "DepartmentWise")
                    //{
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    //}
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Department":
                    System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                    TxtDeptCode.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                    break;

                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    break;
                case "ContractWorker":
                    TxtContractCode.Text = FrmView.listvar;
                    TxtContractName.Text = FrmView.ListSubVar1;
                    break;
                case "EmpType":
                    TxtEmpType.Text = FrmView.listvar;
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                
                double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0;
                DataTable DtEmp = new DataTable();
                con = SW.SwotConnection();
                con.Open();
                string qrydel = "Delete from Tbl_TempEmpAttendanceDet";
                cmd = new SqlCommand(qrydel, con);
                cmd.ExecuteNonQuery();
                con.Close();
                c1FlexGrid1.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, c1FlexGrid1.Rows.Count, c1FlexGrid1.Cols.Count);
                DtEmp.Rows.Clear();
                c1FlexGrid1.Rows.Count = 1;

                if (CmbFirstType.Text == "Late Coming" || CmbFirstType.Text == "Punch Missing")
                {
                //    if (CmbMonth.Text != "" && TxtYear.Text.Trim()!="")
                //    {
                        c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        c1FlexGrid1.Rows.Fixed = 1;
                        c1FlexGrid1.Cols.Count = 6;

                        c1FlexGrid1[0, 0] = "SL.No.";
                        c1FlexGrid1[0, 1] = "Date";
                        c1FlexGrid1[0, 2] = "Employee Code";
                        c1FlexGrid1[0, 3] = "Employee Name";
                        c1FlexGrid1[0, 4] = "In Time";
                        c1FlexGrid1[0, 5] = "Out Time";
                        DataTable DtEmp1 = new DataTable();

                        if (CmbFirstType.Text == "Late Coming" )
                        {
                            DtEmp1 = bl.SelectForm25(TxtDeptCode.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "LatePunch", 0,"", TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, TxtFromDt.Text, TxtToDt.Text);
                           // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                        }
                        else if(CmbFirstType.Text == "Punch Missing")
                        {
                            DtEmp1 = bl.SelectForm25(TxtEmpType.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "MissingPunch", 0, TxtDeptCode.Text, TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, TxtFromDt.Text, TxtToDt.Text);
                           // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "MissingPunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                        }
                        if (CmbFirstType.Text == "Early Out")
                        {
                            DtEmp1 = bl.SelectForm25(TxtEmpType.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "EarlyOut", 0, TxtDeptCode.Text, TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, TxtFromDt.Text, TxtToDt.Text);
                            // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                        }  
                       
                        if (DtEmp1.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtEmp1.Rows.Count; i++)
                            {
                                c1FlexGrid1.Rows.Add();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = Convert.ToDateTime(DtEmp1.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["FirstInTime"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["LastOutTime"].ToString();
                            }
                            c1FlexGrid1.AutoSizeCols();
                            SW.SWRowHeaderNoComp(c1FlexGrid1);
                        }
                    //}
                }

                if ( CmbFirstType.Text == "Early Out")
                {
                    //    if (CmbMonth.Text != "" && TxtYear.Text.Trim()!="")
                    //    {
                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    c1FlexGrid1.Rows.Fixed = 1;
                    c1FlexGrid1.Cols.Count = 7;

                    c1FlexGrid1[0, 0] = "SL.No.";
                    c1FlexGrid1[0, 1] = "Date";
                    c1FlexGrid1[0, 2] = "Employee Code";
                    c1FlexGrid1[0, 3] = "Employee Name";
                    c1FlexGrid1[0, 4] = "In Time";
                    c1FlexGrid1[0, 5] = "Out Time";
                    c1FlexGrid1[0, 6] = "Early Out";
                    DataTable DtEmp1 = new DataTable();

                   
                    if (CmbFirstType.Text == "Early Out")
                    {
                        DtEmp1 = bl.SelectForm25(TxtDeptCode.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "EarlyOut", 0,"", TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, TxtFromDt.Text, TxtToDt.Text);
                        // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                    }

                    if (DtEmp1.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = Convert.ToDateTime(DtEmp1.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["FirstInTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["LastOutTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtEmp1.Rows[i]["EarlyOut"].ToString();
                        }
                        c1FlexGrid1.AutoSizeCols();
                        SW.SWRowHeaderNoComp(c1FlexGrid1);
                    }
                    //}
                }
                if (CmbFirstType.Text == "Leave details")
                {


                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    c1FlexGrid1.Rows.Fixed = 1;
                    c1FlexGrid1.Cols.Count = 8;
                    c1FlexGrid1[0, 0] = "SL.No.";
                    c1FlexGrid1[0, 1] = "Employee Code";
                    c1FlexGrid1[0, 2] = "Employee Name";
                    c1FlexGrid1[0, 3] = "Employee Name";
                    c1FlexGrid1[0, 4] = "First InTime";
                    c1FlexGrid1[0, 5] = "Last OutTime";
                    c1FlexGrid1[0, 6] = "Working Hours";
                    c1FlexGrid1[0, 7] = "Attendance Status";

                    DataTable DtEmp1 = new DataTable();

                    if (CmbFirstType.Text == "Leave details")
                    {
                        DtEmp1 = bl.SelectForm25(TxtEmpType.Text, "", "", "Leave details", 0, TxtDeptCode.Text, "", "", "", TxtFromDt.Text,TxtToDt.Text);
                        // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                    }
                    if (DtEmp1.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["DepartmentCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["FirstInTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["LastOutTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtEmp1.Rows[i]["WorkingHours"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtEmp1.Rows[i]["AttendanceStatus"].ToString();

                        }
                        c1FlexGrid1.AutoSizeCols();
                        SW.SWRowHeaderNoComp(c1FlexGrid1);
                    }

                }
                if (CmbFirstType.Text == "Permission Details")
                {
                    
     
                        c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        c1FlexGrid1.Rows.Fixed = 1;
                        c1FlexGrid1.Cols.Count = 9;
                        c1FlexGrid1[0, 0] = "SL.No.";
                        c1FlexGrid1[0, 1] = "Employee Code";
                        c1FlexGrid1[0, 2] = "Designation Code";
                        c1FlexGrid1[0, 3] = "Designation Name";
                        c1FlexGrid1[0, 4] = "Department Code";
                        c1FlexGrid1[0, 5] = "From Time";
                        c1FlexGrid1[0, 6] = "To Time";
                        c1FlexGrid1[0, 7] = "Total Hours";
                        c1FlexGrid1[0, 8] = "Reason";
                        DataTable DtEmp1 = new DataTable();

                        if (CmbFirstType.Text == "Permission Details")
                        {
                            DtEmp1 = bl.SelectForm25(TxtEmpType.Text, "", "", "PermissionDetails", 0, TxtDeptCode.Text, "", "", "", TxtFromDt.Text, TxtToDt.Text);
                            // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                        }
                        if (DtEmp1.Rows.Count > 0)
                        {
                            for (int i = 0; i < DtEmp1.Rows.Count; i++)
                            {
                                c1FlexGrid1.Rows.Add();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["DesignationCode"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["DesignationName"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["DepartmentCode"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["FromTime"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtEmp1.Rows[i]["ToTime"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtEmp1.Rows[i]["TotalHours"].ToString();
                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = DtEmp1.Rows[i]["Reason"].ToString();
                            }
                            c1FlexGrid1.AutoSizeCols();
                            SW.SWRowHeaderNoComp(c1FlexGrid1);
                        }
                                    
                    }
                if (CmbFirstType.Text == "PresentEmpDetails")
                {


                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    c1FlexGrid1.Rows.Fixed = 1;
                    c1FlexGrid1.Cols.Count = 8;
                    c1FlexGrid1[0, 0] = "SL.No.";
                    c1FlexGrid1[0, 1] = "Employee Code";
                    c1FlexGrid1[0, 2] = "Employee Name";
                    c1FlexGrid1[0, 3] = "Department Code";
                    c1FlexGrid1[0, 4] = "First InTime";
                    c1FlexGrid1[0, 5] = "Last OutTime";
                    c1FlexGrid1[0, 6] = "Working Hours";
                    c1FlexGrid1[0, 7] = "Attendance Status";
                   
                    DataTable DtEmp1 = new DataTable();

                    if (CmbFirstType.Text == "PresentEmpDetails")
                    {
                        DtEmp1 = bl.SelectForm25(TxtEmpType.Text, "", "", "PresentEmpDetails", 0, TxtDeptCode.Text, "", "", "",TxtFromDt.Text,TxtToDt.Text);
                        // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                    }
                    if (DtEmp1.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["DepartmentCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["FirstInTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["LastOutTime"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = DtEmp1.Rows[i]["WorkingHours"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = DtEmp1.Rows[i]["AttendanceStatus"].ToString();
                            
                        }
                        c1FlexGrid1.AutoSizeCols();
                        SW.SWRowHeaderNoComp(c1FlexGrid1);
                    }

                }
                if (CmbFirstType.Text == "Un-PunchDetails")
                {


                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    c1FlexGrid1.Rows.Fixed = 1;
                    c1FlexGrid1.Cols.Count = 5;
                    c1FlexGrid1[0, 0] = "SL.No.";
                    c1FlexGrid1[0, 1] = "Date";
                    c1FlexGrid1[0, 2] = "Employee Code";
                    c1FlexGrid1[0, 3] = "Employee Name";
                    c1FlexGrid1[0, 4] = "Department";
                    //c1FlexGrid1[0, 5] = "Out Time";

                    DataTable DtEmp1 = new DataTable();

                    if (CmbFirstType.Text == "Un-PunchDetails")
                    {
                        DtEmp1 = bl.SelectForm25(TxtEmpType.Text, "", "", "Un-PunchDetails", 0, TxtDeptCode.Text, "", "", "", TxtDate.Text,"");
                        // DtEmp1 = bl.SelectPunchReportDet(TxtEmpType.Text, "LatePunch", (CmbMonth.SelectedIndex + 1).ToString(), TxtYear.Text);
                    }
                    if (DtEmp1.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = TxtDate.Text;
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();
                           // c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = DtEmp1.Rows[i]["LastOutTime"].ToString();

                        }
                        c1FlexGrid1.AutoSizeCols();
                        SW.SWRowHeaderNoComp(c1FlexGrid1);
                    }

                }
                if (CmbFirstType.Text == "Attendance Register")
                {
                    if (CmbMonth.Text != "")
                    {
                        c1FlexGrid1.Cols.Frozen = 2;
                        c1FlexGrid1.Rows.Frozen = 2;
                        c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        c1FlexGrid1.Rows.Fixed = 2;
                        c1FlexGrid1.Rows.Count = 2;
                        c1FlexGrid1.Cols.Count = 8;
                        c1FlexGrid1.Rows[0].AllowMerging = true;
                        c1FlexGrid1.Rows[1].AllowMerging = true;
                        c1FlexGrid1.Cols[0].AllowMerging = true;
                        c1FlexGrid1.Cols[1].AllowMerging = true;
                        c1FlexGrid1.Cols[2].AllowMerging = true;
                        c1FlexGrid1.Cols[3].AllowMerging = true;
                        c1FlexGrid1.Cols[4].AllowMerging = true;
                        c1FlexGrid1.Cols[5].AllowMerging = true;
                        c1FlexGrid1.Cols[6].AllowMerging = true;
                        c1FlexGrid1.Cols[7].AllowMerging = true;

                        c1FlexGrid1[0, 0] = "SL.No.";
                        c1FlexGrid1[1, 0] = "";
                        c1FlexGrid1[0, 2] = "Employee Name";
                        c1FlexGrid1[0, 1] = "Employee Code";
                        c1FlexGrid1[0, 2] = "Employee Name";
                        c1FlexGrid1[1, 1] = "";
                        c1FlexGrid1[1, 2] = "";
                        c1FlexGrid1[0, 3] = "Department Name";
                        c1FlexGrid1[1, 3] = "";
                        c1FlexGrid1[0, 4] = "Designation";
                        c1FlexGrid1[1, 4] = "";

                        TxtPresent.Visible = true;
                        TxtAbsent.Visible = true;
                        LblPre.Visible = true;
                        lblAbs.Visible = true;
                        int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex);
                        c1FlexGrid1.Cols.Add(monthDays);
                        ///Dates///
                        ///
                        c1FlexGrid1.Cols[monthDays + 5].AllowMerging = true;
                        c1FlexGrid1[0, monthDays + 5] = "No.of days Present";
                        c1FlexGrid1[1, monthDays + 5] = "";
                        c1FlexGrid1.Cols[monthDays + 6].AllowMerging = true;
                        c1FlexGrid1[0, monthDays + 6] = "No.of days Absent";
                        c1FlexGrid1[1, monthDays + 6] = "";
                        c1FlexGrid1.Cols[monthDays + 7].AllowMerging = true;
                        c1FlexGrid1[0, monthDays + 7] = "No.of Holidays";
                        c1FlexGrid1[1, monthDays + 7] = "";
                        for (int i = 1; i <= monthDays; i++)
                        {
                            c1FlexGrid1[0, i + 4] = "Dates";
                            c1FlexGrid1.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            c1FlexGrid1[1, i + 4] = i;
                            c1FlexGrid1.AutoSizeCols();
                            c1FlexGrid1.Cols[i + 4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        }
                        c1FlexGrid1.Rows.Count = 2;
                        DataTable DtEmp1 = new DataTable();

                        DtEmp1 = bl.SelectForm25(TxtDeptCode.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "EmployeeAttendance", monthDays, "", TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, "", "");
                        DataTable dtDate = new DataTable();
                        dtDate = bl.SelectForm25(TxtDeptCode.Text, Convert.ToString(CmbMonth.SelectedIndex), TxtYear.Text, "Dates1", monthDays, "", TxtContractCode.Text, CmbEmpcat.Text, CmbFilterBy.Text, "", "");




                        if (DtEmp1.Rows.Count > 0)
                        {
                            if (ChkOT.Checked == true)
                            {
                                for (int j = 0; j < DtEmp1.Rows.Count; j++)
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[j]["EmployeeCode"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[j]["EmployeeName"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[j]["DepartmentName"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[j]["DesignationName"].ToString();
                                    totPre = 0;
                                    totabs = 0;
                                    totholi = 0;

                                    c1FlexGrid1.Rows.Add();
                                    string Othours, Othours1;
                                    int NewHours = 0, NewMinute = 0;
                                    for (int i = 1; i <= monthDays; i++)
                                    {
                                        var Results1 = from row in dtDate.AsEnumerable()
                                                       where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, 1])) && (Convert.ToDateTime(row.Field<DateTime>("attendancedate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 4])))
                                                       select row;
                                        DataTable Found1 = new DataTable();
                                        if (Results1.Any())
                                        {
                                            Found1 = Results1.CopyToDataTable();
                                        }
                                        if (Found1.Rows.Count > 0)
                                        {
                                            if (Convert.ToString(Found1.Rows[0]["OTHours"]) != "00:00")
                                            {
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Found1.Rows[0]["OTHours"];
                                            }

                                            Othours = Convert.ToString(Found1.Rows[0]["OTHours"]).Substring(0, 2);
                                            Othours1 = Convert.ToString(Found1.Rows[0]["OTHours"]).Substring(3, 2);
                                            if (string.IsNullOrEmpty(Othours))
                                            {
                                                Othours = "0";
                                            }

                                            if (string.IsNullOrEmpty(Othours1))
                                            {
                                                Othours1 = "0";
                                            }

                                            NewHours += Convert.ToInt32(Othours);
                                            NewMinute += Convert.ToInt32(Othours1);

                                            if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                                {
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, i + 4] = "X";
                                                    totPre++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, monthDays + 5] = totPre;
                                                    TotalPresent++;
                                                }
                                                else
                                                {
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, i + 4] = "X/A";
                                                    totPre += 0.5;
                                                    totabs += 0.5;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, monthDays + 5] = totPre;
                                                    TotalPresent += 0.5;
                                                    TotalAbsent += 0.5;
                                                }
                                            }
                                            else if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Absent")
                                            {
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, i + 4] = "A";
                                                totabs++;
                                                TotalAbsent++;
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, monthDays + 6] = totabs;
                                            }
                                            else
                                            {
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, i + 4] = Found1.Rows[0]["AttendanceStatus"].ToString();
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "Present") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "WO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "HO"))
                                                {
                                                    totabs++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, monthDays + 6] = totabs;
                                                    TotalAbsent++;
                                                }
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "WO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "HO"))
                                                {
                                                    totholi++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 2, monthDays + 7] = totholi;
                                                }
                                            }

                                        }
                                    }
                                    int NewHours1 = (NewMinute - NewMinute % 60) / 60;
                                    NewMinute = (NewMinute - NewHours1 * 60);
                                    NewHours1 = NewHours1 + NewHours;
                                    string Hours = "", TimeMIN = "";
                                    if (NewHours < 10)
                                    {
                                        Hours = "0" + NewHours1;
                                    }
                                    else
                                    {
                                        Hours = Convert.ToString(NewHours1);
                                    }
                                    if (NewMinute < 10)
                                    {
                                        TimeMIN = "0" + NewMinute;
                                    }
                                    else
                                    {
                                        TimeMIN = Convert.ToString(NewMinute);
                                    }
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = Hours + ":" + TimeMIN;

                                }
                            }
                            else
                            {

                                //#region Old Code       Modified By Thangarasu On 02-11-2017

                                //for (int j = 0; j < DtEmp1.Rows.Count; j++)
                                //{
                                //    c1FlexGrid1.Rows.Add();
                                //    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[j]["EmployeeCode"].ToString();
                                //    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[j]["EmployeeName"].ToString();
                                //    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[j]["DepartmentName"].ToString();
                                //    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[j]["DesignationName"].ToString();
                                //    totPre = 0;
                                //    totabs = 0;
                                //    totholi = 0;

                                //    for (int i = 1; i <= monthDays; i++)
                                //    {
                                //        var Results1 = from row in dtDate.AsEnumerable()
                                //                       where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1])) && (Convert.ToDateTime(row.Field<DateTime>("attendancedate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 4])))
                                //                       select row;
                                //        DataTable Found1 = new DataTable();
                                //        if (Results1.Any())
                                //        {
                                //            Found1 = Results1.CopyToDataTable();
                                //        }
                                //        if (Found1.Rows.Count > 0)
                                //        {
                                //            if (Convert.ToString(Found1.Rows[0]["OTHours"]) != "00:00")
                                //            {
                                //                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Found1.Rows[0]["OTHours"];
                                //            }

                                //            if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                //            {
                                //                if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                //                {
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "X";
                                //                    totPre++;
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                //                    TotalPresent++;
                                //                }
                                //                else
                                //                {
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "X/A";
                                //                    totPre += 0.5;
                                //                    totabs += 0.5;
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                //                    TotalPresent += 0.5;
                                //                    TotalAbsent += 0.5;
                                //                }
                                //            }
                                //            else if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Absent")
                                //            {
                                //                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "A";
                                //                totabs++;
                                //                TotalAbsent++;
                                //                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                //            }
                                //            else
                                //            {
                                //                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Found1.Rows[0]["AttendanceStatus"].ToString();
                                //                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "Present") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "WO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "HO"))
                                //                {
                                //                    totabs++;
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                //                    TotalAbsent++;
                                //                }
                                //                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "WO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "HO"))
                                //                {
                                //                    totholi++;
                                //                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 7] = totholi;
                                //                }
                                //            }

                                //        }
                                //    }
                                //}
                                //#endregion



                                for (int j = 0; j < DtEmp1.Rows.Count; j++)
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = DtEmp1.Rows[j]["EmployeeCode"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = DtEmp1.Rows[j]["EmployeeName"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = DtEmp1.Rows[j]["DepartmentName"].ToString();
                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = DtEmp1.Rows[j]["DesignationName"].ToString();
                                    totPre = 0;
                                    totabs = 0;
                                    totholi = 0;

                                    for (int i = 1; i <= monthDays; i++)
                                    {
                                        var Results1 = from row in dtDate.AsEnumerable()
                                                       where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1])) && (Convert.ToDateTime(row.Field<DateTime>("attendancedate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 4])))
                                                       select row;
                                        DataTable Found1 = new DataTable();
                                        if (Results1.Any())
                                        {
                                            Found1 = Results1.CopyToDataTable();
                                        }
                                        if (Found1.Rows.Count > 0)
                                        {
                                            if (Convert.ToString(Found1.Rows[0]["OTHours"]) != "00:00")
                                            {
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Found1.Rows[0]["OTHours"];
                                            }
                                            //MODIFIED BY HEMADEVI A
                                            //if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                            if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present"
                                                 || Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO" || Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL"
                                                || Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "OD" || Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL")
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                                {
                                                   
                                                     if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                                     {
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "X";
                                                         totPre++;
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                         TotalPresent++;
                                                     }
                                                     else
                                                     {
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Convert.ToString(Found1.Rows[0]["AttendanceStatus"]);
                                                         totPre++;
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                         TotalPresent++;
                                                     }
                                                     if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "OD")
                                                     {
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "OD";
                                                         totPre++;
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                         TotalPresent++;
                                                     }
                                                     if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL")
                                                     {
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "CL";
                                                         totPre++;
                                                         c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                         TotalPresent++;
                                                     }
                                                }
                                                else
                                                {
                                                    if (Convert.ToString(Found1.Rows[0]["IfHalfDay"]) != "Absent" && Convert.ToString(Found1.Rows[0]["IfHalfDay"]) != "")
                                                    {
                                                        if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                                        {
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "X/" + Convert.ToString(Found1.Rows[0]["IfHalfDay"]);

                                                            totPre ++;
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                            TotalAbsent ++;
                                                            TotalPresent ++;
                                                        }
                                                        else
                                                        {
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) + "/" + Convert.ToString(Found1.Rows[0]["IfHalfDay"]);

                                                            totPre += 0.5;
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                            TotalAbsent += 0.5;
                                                            TotalPresent += 0.5;
                                                        }
                                                    }
                                                    else
                                                    {
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "X/A";
                                                        totPre += 0.5;
                                                        totabs += 0.5;
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                        TotalPresent += 0.5;
                                                        TotalAbsent += 0.5;
                                                    }
                                                }
                                            }
                                            else if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Absent")
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                                {
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "A";
                                                    totabs++;
                                                    TotalAbsent++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                }
                                                else
                                                {
                                                    if (Convert.ToString(Found1.Rows[0]["IfHalfDay"]) != "Absent" && Convert.ToString(Found1.Rows[0]["IfHalfDay"]) != "" && Convert.ToString(Found1.Rows[0]["IfHalfDay"]) == "Present")
                                                    {
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "A/X" + Convert.ToString(Found1.Rows[0]["IfHalfDay"]);
                                                        totPre += 0.5;
                                                        totabs += 0.5;
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 5] = totPre;
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                        TotalPresent += 0.5;
                                                        TotalAbsent += 0.5;
                                                    }
                                                    else
                                                    {
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = "A/" + Convert.ToString(Found1.Rows[0]["IfHalfDay"]);
                                                        totabs++;
                                                        TotalAbsent++;
                                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                    }
                                                }
                                            }
                                            else
                                            {
                                                c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, i + 4] = Found1.Rows[0]["AttendanceStatus"].ToString();
                                                //MODIFIED BY HEMADEVI A
                                                //if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "Present") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "WO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "HO"))
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "Present") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "WO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "HO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "CO"))
                                                {
                                                    totabs++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 6] = totabs;
                                                    TotalAbsent++;
                                                }
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "WO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "HO"))
                                                {
                                                    totholi++;
                                                    c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, monthDays + 7] = totholi;
                                                }
                                            }

                                        }
                                    }
                                }
                            }
                        }
                      

                   
                            c1FlexGrid1.AutoSizeCols();
                            //SW.SWRowHeaderNoComp(c1FlexGrid1);

                            if (c1FlexGrid1.Rows.Count != 0)
                            {
                                for (int y = 0; y < c1FlexGrid1.Rows.Count -2; y++)
                                {
                                    c1FlexGrid1[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                                }
                            }
                       // }
                        TxtAbsent.Text = TotalAbsent.ToString();
                        TxtPresent.Text = TotalPresent.ToString();
                    }
                    else
                    {
                        MessageBox.Show("Please select month", SW.strCompanyName);
                    }
                    if (CmbFirstType.Text == "Attendance Register")
                    {
                        chart1.Visible = false;
                    }

                }
                if (CmbFirstType.Text == "DateWise")
                {
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1.Cols.Count = 9;
                    c1FlexGrid1[0, 0] = "SL.No";
                    c1FlexGrid1[0, 1] = "Employee Code";
                    c1FlexGrid1[0, 2] = "Employee Name";
                    c1FlexGrid1[0, 3] = "Punch Details";
                    c1FlexGrid1[0, 4] = "First In";
                    c1FlexGrid1[0, 5] = "Last Out";
                    c1FlexGrid1[0, 6] = "Total Hours";
                    c1FlexGrid1[0, 7] = "OT Hours";
                    c1FlexGrid1[0, 8] = "Status";
                    c1FlexGrid1.Cols[1].Width = 100;
                    c1FlexGrid1.Cols[2].Width = 100;
                    c1FlexGrid1.Cols[3].Width = 100;
                    c1FlexGrid1.Cols[4].Width = 100;
                    c1FlexGrid1.Cols[5].Width = 100;
                    c1FlexGrid1.Cols[6].Width = 100;
                    c1FlexGrid1.Cols[7].Width = 100;
                    c1FlexGrid1.Cols[8].Width = 100;
                    TxtPresent.Visible = true;
                    TxtAbsent.Visible = true;
                    LblPre.Visible = true;
                    lblAbs.Visible = true;

                    DtEmp = bl.SelectForm25(TxtEmpType.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchReport", 0, TxtDeptCode.Text, TxtContractCode.Text, CmbEmpcat.Text,CmbFilterBy.Text,"","");
                    if (DtEmp.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtEmp.Rows.Count; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i + 1, 1] = DtEmp.Rows[i]["EmployeeCode"].ToString();
                            c1FlexGrid1[i + 1, 2] = DtEmp.Rows[i]["employeename"].ToString();
                        }
                    }
                    dt = bl.SelectPunchReport("", TxtDate.Text, TxtDate.Text, "Date");
                    for (int i = 1; i < c1FlexGrid1.Rows.Count; i++)
                    {
                        dt = bl.SelectPunchReportDet(c1FlexGrid1[i, 1].ToString(), "InOut", TxtDate.Text, "");
                        String PunctDet = "", PunctDet1 = "";
                        if (dt.Rows.Count > 0)
                        {
                            DataTable DtPunch = new DataTable();

                            DtPunch = bl.SelectPunchReportDet(c1FlexGrid1[i, 1].ToString(), "Punch", TxtDate.Text, "");
                            if (DtPunch.Rows.Count > 0)
                            {
                                for (int k = 0; k < DtPunch.Rows.Count; k++)
                                {
                                    PunctDet1 = DtPunch.Rows[k]["Details"].ToString();
                                    PunctDet = PunctDet + "," + PunctDet1;
                                }
                                PunctDet.First();
                                c1FlexGrid1[i, 3] = PunctDet;
                            }
                        }
                        DataTable DtAutoAttendance = new DataTable();
                        DtAutoAttendance = bl.SelectPunchReportDet(c1FlexGrid1[i, 1].ToString(), "AutoAttendance", TxtDate.Text, "");
                        if (DtAutoAttendance.Rows.Count > 0)
                        {
                            c1FlexGrid1[i, 8] = DtAutoAttendance.Rows[0]["AttendanceStatus"].ToString();

                        }
                        else
                        {
                            c1FlexGrid1[i, 8] = "Absent";
                        }

                        if (!string.IsNullOrEmpty(Convert.ToString(c1FlexGrid1[i, 3])))
                        {
                            string IN1 = PunctDet.Substring(1, 2);
                            string IN2 = PunctDet.Substring(4, 2);
                            string In = (IN1 + ":" + IN2);
                            string Out = Convert.ToString(c1FlexGrid1[i, 3]).Substring(5);
                            string Out2 = PunctDet.Substring(PunctDet.Length - 5);
                            DateTime dt1 = Convert.ToDateTime(In);
                            DateTime dt2 = Convert.ToDateTime(Out2);
                            c1FlexGrid1[i, 4] = In;
                            c1FlexGrid1[i, 5] = Out2;
                            TimeSpan ts = dt2 - dt1;
                            c1FlexGrid1[i, 6] = ts;
                            string OT1 = Out2.Substring(0, 2);
                            if (Convert.ToDouble(OT1) >= 19)
                            {
                                TimeSpan tsOT;
                                string OTS = "18:00";
                                string OT2 = Out2.Substring(3, 2);
                                if (Convert.ToDouble(OT2) <= 30)
                                {
                                    tsOT = dt2 - Convert.ToDateTime(OTS);
                                    c1FlexGrid1[i, 7] = Convert.ToString(tsOT).Substring(0, 2)+"."+  "00";
                                }
                                else if(Convert.ToDouble(OT2) > 30)
                                {
                                    tsOT = dt2 - Convert.ToDateTime(OTS);
                                    c1FlexGrid1[i, 7] = Convert.ToString(tsOT).Substring(0, 2)+"." + "50";
                                }
                            }
                            else
                            {
                                c1FlexGrid1[i, 7] = "0.0";
                            }
                          //  c1FlexGrid1[i, 8] = "Present";
                           // TotalPresent++;
                        }
                        else
                        {
                            c1FlexGrid1[i, 6] = "00:00";
                            c1FlexGrid1[i, 7] = "0.0";
                            c1FlexGrid1[i, 4] = "00:00";
                            c1FlexGrid1[i, 5] = "00:00";
                           
                        }
                        if (Convert.ToString(c1FlexGrid1[i, 8]) == "Absent")
                        {
                            DataTable DTSat = bl.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                            DataTable DTSun1 = bl.SelectAttendance(TxtDate.Text, "Sunday", "", "");
                            DataTable DTL = bl.SelectAttendance(TxtDate.Text, "Leave", "", "");

                            if (DTSat.Rows.Count > 0)
                            {
                                c1FlexGrid1[i, 8] = "WO";
                            }
                            else if (DTL.Rows.Count > 0)
                            {
                                c1FlexGrid1[i, 8] = "HO";
                            }
                            else if (DTSun1.Rows.Count > 0)
                            {
                                if (DTSun1.Rows[0]["Day"].ToString() == "Sunday")
                                {
                                    c1FlexGrid1[i, 8] = "WO";
                                }
                            }
                        }
                    }
                    SW.SWRowHeaderNoComp(c1FlexGrid1);
                }
                else if (CmbFirstType.Text == "EmployeeWise")
                {
                    //if (TxtEmployeeCode.Text == "")
                    //{
                    //    MessageBox.Show("Employee Code should not be empty",SW.strCompanyName);
                    //    return;
                    //}
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1.Cols.Count = 10;
                    c1FlexGrid1[0, 0] = "SL.No.";
                    c1FlexGrid1[0, 1] = "Attendance Date";
                    c1FlexGrid1[0, 2] = "Punch Details";
                    c1FlexGrid1[0, 3] = "First In";
                    c1FlexGrid1[0, 4] = "Last Out";
                    c1FlexGrid1[0, 5] = "Total Hours";
                    c1FlexGrid1[0, 6] = "OT Hours";
                    c1FlexGrid1[0, 7] = "Status";
                    c1FlexGrid1[0, 8] = "Employee Code";
                    c1FlexGrid1[0, 9] = "Employee Name";
                    c1FlexGrid1.Cols[1].Width = 100;
                    c1FlexGrid1.Cols[2].Width = 100;
                    c1FlexGrid1.Cols[3].Width = 100;
                    c1FlexGrid1.Cols[4].Width = 100;
                    c1FlexGrid1.Cols[5].Width = 100;
                    c1FlexGrid1.Cols[6].Width = 100;
                    c1FlexGrid1.Cols[7].Width = 100;
                    c1FlexGrid1.Cols[8].Width = 100;
                    c1FlexGrid1.Cols[9].Width = 100;
                    TxtPresent.Visible = true;
                    TxtAbsent.Visible = true;
                    LblPre.Visible = true;
                    lblAbs.Visible = true;

                    dt = bl.SelectPunchReport(TxtEmployeeCode.Text, TxtFromDt.Text, TxtToDt.Text, "Employee");
                    if (dt.Rows.Count >= 0)
                    {
                        DataTable DtDate = new DataTable();
                        DtDate = bl.SelectDates(TxtFromDt.Text, TxtToDt.Text);
                        if (TxtEmployeeCode.Text == "")
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                c1FlexGrid1.Rows.Add();
                                c1FlexGrid1[i + 1, 1] = (Convert.ToDateTime(dt.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy"));
                                c1FlexGrid1[i + 1, 8] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                                c1FlexGrid1[i + 1, 9] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(dt.Rows[i]["EmployeeCode"]));
                            }
                        }
                        else
                        {
                            if (DtDate.Rows.Count > 0)
                            {
                                for (int i = 0; i < DtDate.Rows.Count; i++)
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[i + 1, 1] = (Convert.ToDateTime(DtDate.Rows[i]["Date"]).ToString("dd/MM/yyyy"));
                                    c1FlexGrid1[i + 1, 8] = Convert.ToString(TxtEmployeeCode.Text);
                                    c1FlexGrid1[i + 1, 9] = Convert.ToString(TxtEmployeeName.Text);
                                }
                            }
                        }
                        
                        DataTable DtIO = new DataTable();
                        for (int j = 1; j < c1FlexGrid1.Rows.Count; j++)
                        {
                            DtIO = bl.SelectPunchReportDet(TxtEmployeeCode.Text, "InOutEmpWise", c1FlexGrid1[j, 1].ToString(), "");
                            String PunctDet = "", PunctDet1 = "";
                            if (DtIO.Rows.Count > 0)
                            {
                                DataTable DtPunch = new DataTable();

                                DtPunch = bl.SelectPunchReportDet(TxtEmployeeCode.Text, "EmployeeBasedPunch", c1FlexGrid1[j, 1].ToString(), "");
                                if (DtPunch.Rows.Count > 0)
                                {
                                    for (int k = 0; k < DtPunch.Rows.Count; k++)
                                    {
                                        PunctDet1 = DtPunch.Rows[k]["Details"].ToString();
                                        PunctDet = PunctDet + "," + PunctDet1;
                                    }
                                    PunctDet.First();
                                    c1FlexGrid1[j, 2] = PunctDet;
                                }
                            }

                            DataTable DtAutoAttendance = new DataTable();
                            DtAutoAttendance = bl.SelectPunchReportDet(TxtEmployeeCode.Text, "AutoAttendance", Convert.ToString(c1FlexGrid1[j, 1]), "");
                            if (DtAutoAttendance.Rows.Count > 0)
                            {
                                c1FlexGrid1[j, 7] = DtAutoAttendance.Rows[0]["AttendanceStatus"].ToString();
                            }
                            else
                            {
                                c1FlexGrid1[j, 7] = "Absent";
                            }
                            if (!string.IsNullOrEmpty(Convert.ToString(c1FlexGrid1[j, 2])))
                            {
                                string Out2 = "00:00";
                                string IN1 = PunctDet.Substring(1, 2);
                                string IN2 = PunctDet.Substring(4, 2);
                                //if (Convert.ToDouble(PunctDet.Substring(1, 2)) == 8)
                                //{
                                //    IN1 = "09";
                                //    IN2 = "00";
                                //}
                                string In = (IN1 + ":" + IN2);
                                string Out = Convert.ToString(c1FlexGrid1[j, 2]).Substring(5);
                                Out2 = PunctDet.Substring(PunctDet.Length - 5);
                                DateTime dt1 = Convert.ToDateTime(In);
                                DateTime dt2 = Convert.ToDateTime(Out2);
                                TimeSpan ts = dt2 - dt1;
                                c1FlexGrid1[j, 3] = In;
                                c1FlexGrid1[j, 4] = Out2;
                                c1FlexGrid1[j, 5] = ts;

                                if (string.IsNullOrEmpty(Convert.ToString(c1FlexGrid1[j, 7])))
                                {
                                    c1FlexGrid1[j, 7] = "Present";
                                }
                                if (Convert.ToString(c1FlexGrid1[j, 7]) == "Present")
                                {
                                    string OT1 = Out2.Substring(0, 2);
                                    if (Convert.ToDouble(OT1) >= 19)
                                    {
                                        TimeSpan tsOT;
                                        string OTS = "18:00";
                                        string OT2 = Out2.Substring(3, 2);
                                        if (Convert.ToDouble(OT2) <= 30)
                                        {
                                            tsOT = dt2 - Convert.ToDateTime(OTS);
                                            c1FlexGrid1[j, 6] = Convert.ToString(tsOT).Substring(0, 2) + "." + "00";
                                        }
                                        else if (Convert.ToDouble(OT2) > 30)
                                        {
                                            tsOT = dt2 - Convert.ToDateTime(OTS);
                                            c1FlexGrid1[j, 6] = Convert.ToString(tsOT).Substring(0, 2) + "." + "50";
                                        }
                                    }
                                    else
                                    {
                                        c1FlexGrid1[j, 6] = "0.0";
                                    }
                                }
                                else
                                {

                                    //  c1FlexGrid1[j, 6] = Convert.ToString(ts).Substring(0, 2) + "." + Convert.ToString(ts).Substring(3, 2);

                                    if (Convert.ToDouble(Convert.ToString(ts).Length) == 8)
                                    {
                                        if (Convert.ToDouble(Convert.ToString(ts).Substring(3, 2)) <= 30)
                                        {

                                            //  c1FlexGrid1[j, 6] = Convert.ToString(ts).Substring(0, 2) + "." + "00";
                                            c1FlexGrid1[j, 6] = Convert.ToDouble(Convert.ToString(ts).Substring(0, 2)) - 0.5;
                                        }
                                        else if (Convert.ToDouble(Convert.ToString(ts).Substring(3, 2)) > 30)
                                        {

                                            // c1FlexGrid1[j, 6] = Convert.ToString(ts).Substring(0, 2) + "." + "50";
                                            c1FlexGrid1[j, 6] = Convert.ToString(ts).Substring(0, 2) + "." + "00";
                                        }
                                    }
                                }
                            }
                            else
                            {
                                c1FlexGrid1[j, 3] = "00:00";
                                c1FlexGrid1[j, 4] = "00:00";
                            }

                            if (Convert.ToString(c1FlexGrid1[j, 7]) == "Absent")
                            {
                                DataTable DTSat = bl.SelectAttendance(c1FlexGrid1[j, 1].ToString(), "Saturday", "", "");
                                DataTable DTSun1 = bl.SelectAttendance(c1FlexGrid1[j, 1].ToString(), "Sunday", "", "");
                                DataTable DTL = bl.SelectAttendance(c1FlexGrid1[j, 1].ToString(), "Leave", "", "");

                                if (DTSat.Rows.Count > 0)
                                {
                                    c1FlexGrid1[j, 7] = "WO";
                                }
                                else if (DTL.Rows.Count > 0)
                                {
                                    c1FlexGrid1[j, 7] = "HO";
                                }
                                else if (DTSun1.Rows.Count > 0)
                                {
                                    if (DTSun1.Rows[0]["Day"].ToString() == "Sunday")
                                    {
                                        c1FlexGrid1[j, 7] = "WO";
                                       
                                    }
                                }
                            }
                            if (Convert.ToString(c1FlexGrid1[j, 2]) == "")
                            {
                                c1FlexGrid1[j, 5] = "00:00";
                                c1FlexGrid1[j, 6] = "0.0";
                            }

                        }
                      
                    }
                    SW.SWRowHeaderNoComp(c1FlexGrid1);
                }
                if (CmbFirstType.Text == "DateWise" || CmbFirstType.Text == "EmployeeWise")
                {
                    double HalfPresent = 0;
                    DataTable DtAutoAttendance = new DataTable();
                    TotalPresent = 0;
                    TotalAbsent = 0;
                    for (int j = 1; j < c1FlexGrid1.Rows.Count; j++)
                    {
                        if (CmbFirstType.Text == "DateWise")
                        {
                            if (Convert.ToString(c1FlexGrid1[j, 8]) == "Present" || Convert.ToString(c1FlexGrid1[j, 8]) == "OD")
                            {
                                TotalPresent++;
                            }
                            else if (Convert.ToString(c1FlexGrid1[j, 8]) != "Present" && Convert.ToString(c1FlexGrid1[j, 8]) != "OD" && Convert.ToString(c1FlexGrid1[j, 8]) != "WO" && Convert.ToString(c1FlexGrid1[j, 8]) != "HO")
                            {
                                TotalAbsent++;
                            }
                            if (Convert.ToString(c1FlexGrid1[j, 6]) != "00:00")
                            {
                                DtAutoAttendance = bl.SelectPunchReportDet(c1FlexGrid1[j, 1].ToString(), "HalfAttendance", TxtDate.Text, "");
                                if (Convert.ToDouble(c1FlexGrid1[j, 6].ToString().Substring(0, 2)) < 5)
                                {
                                    HalfPresent++;
                                    if (DtAutoAttendance.Rows.Count == 0)
                                    {
                                        HalfPresent--;
                                    }
                                }
                                
                            }
                            else if (Convert.ToString(c1FlexGrid1[j, 6]) == "00:00")
                            {
                                DtAutoAttendance = bl.SelectPunchReportDet(c1FlexGrid1[j, 1].ToString(), "HalfAttendance", TxtDate.Text, "");
                                if (DtAutoAttendance.Rows.Count > 0)
                                {
                                    HalfPresent++;
                                }
                            }
                        }
                        else
                        {
                            if (Convert.ToString(c1FlexGrid1[j, 7]) == "Present" || Convert.ToString(c1FlexGrid1[j, 7]) == "OD")
                            {
                                TotalPresent++;
                            }
                            else if (Convert.ToString(c1FlexGrid1[j, 7]) != "Present" && Convert.ToString(c1FlexGrid1[j, 7]) != "OD" && Convert.ToString(c1FlexGrid1[j, 7]) != "WO" && Convert.ToString(c1FlexGrid1[j, 7]) != "HO")
                            {
                                TotalAbsent++;
                            }
                            if (Convert.ToString(c1FlexGrid1[j, 5]) != "00:00")
                            {
                                DtAutoAttendance = bl.SelectPunchReportDet(TxtEmployeeCode.Text, "HalfAttendance", Convert.ToString(c1FlexGrid1[j, 1]), "");
                                if (Convert.ToDouble(c1FlexGrid1[j, 5].ToString().Substring(0, 2)) < 5)
                                {
                                    HalfPresent++;
                                    if (DtAutoAttendance.Rows.Count == 0)
                                    {
                                        HalfPresent--;
                                    }
                                }
                            }
                            else if (Convert.ToString(c1FlexGrid1[j, 5]) == "00:00")
                            {
                                DtAutoAttendance = bl.SelectPunchReportDet(TxtEmployeeCode.Text, "HalfAttendance", Convert.ToString(c1FlexGrid1[j, 1]), "");
                                if (DtAutoAttendance.Rows.Count > 0)
                                {
                                    HalfPresent++;
                                }
                            }
                        }
                    }

                    TxtPresent.Text = TotalPresent.ToString();
                    TxtAbsent.Text = TotalAbsent.ToString();
                    TxtHalfPresent.Text = HalfPresent.ToString();
                    chart1.Visible = true;
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    string[] seriesArray = { "Present", "Absent" };
                    int[] pointsArray = { Convert.ToInt32(TxtPresent.Text), Convert.ToInt32(TxtAbsent.Text) };
                    chart1.ChartAreas["ChartArea1"].Area3DStyle.Enable3D = true;
                    chart1.ChartAreas["ChartArea1"].AxisY.IsMarginVisible = true;

                    // Set palette.
                    this.chart1.Palette = ChartColorPalette.SeaGreen;

                    // Set title.
                    this.chart1.Titles.Add("Employees");

                    // Add series.
                    for (int i = 0; i < seriesArray.Length; i++)
                    {
                        // Add series.
                        Series series = this.chart1.Series.Add(seriesArray[i]);
                        // Add point.
                        series.Points.Add(pointsArray[i]);
                        if (seriesArray[i] == "Present")
                        {
                            series.Color = Color.Green;
                        }
                        else
                        {
                            series.Color = Color.Red;
                        }
                    }
                }
                if (CmbFirstType.Text == "EmployeeWise")
                {
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, 6);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PunchReport_Load(object sender, EventArgs e)
        {
            
            CmbFirstType.SelectedIndex = 0;
            if (CmbFirstType.Text == "DateWise")
            {
                TxtDate.Visible = true;
                LblDate.Visible = true;
                //CmbDepartment.Visible = true;
                TxtDeptName.Visible = true;
                TxtDeptCode.Visible = true;
                LblDate.Visible = true;
                LblDept.Visible = true;
                TxtDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FromDtp.Visible = false;
                ToDtp.Visible = false;
                ///    ///
                TxtFromDt.Visible = false;
                TxtToDt.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblEmpl.Visible = false;
                LblFrmDt.Visible = false;
                LblToDt.Visible = false;
                dateTimePicker1.Visible = true;
               // LblType.Visible = true;
                TxtPresent.Visible = true;
                TxtAbsent.Visible = true;
                LblPre.Visible = true;
                lblAbs.Visible = true;
              
                TxtFromDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            }
            else if (CmbFirstType.Text == "EmployeeWise")
            {
                //LblType.Visible = false;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                //CmbDepartment.Visible = false;
                TxtDeptName.Visible = false;
                TxtDeptCode.Visible = false;
                LblDate.Visible = false;
                LblDept.Visible = false;
                ///    ///
                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                TxtEmployeeCode.Visible = true;
                TxtEmployeeName.Visible = true;
                LblEmpl.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                FromDtp.Visible = true;
                ToDtp.Visible = true;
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

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            // Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            CmbPrint.SelectedIndex = -1;
            CmbFirstType.SelectedIndex = 0;
            
            this.chart1.Series.Clear();
            this.chart1.Titles.Clear();
            TxtDate.Visible = false;
            LblDate.Visible = false;
            //CmbDepartment.Visible = false;
            TxtDeptName.Visible = false;
            TxtDeptCode.Visible = false;
            LblDate.Visible = false;
            LblDept.Visible = false;
            FromDtp.Visible = false;
            ToDtp.Visible = false;
            dateTimePicker1.Visible = false;

            ///    lbl
            ///    
            //LblType.Visible = false;
            TxtFromDt.Visible = false;
            TxtToDt.Visible = false;
            TxtEmployeeCode.Visible = false;
            TxtEmployeeName.Visible = false;
            LblEmpl.Visible = false;
            LblFrmDt.Visible = false;
            LblToDt.Visible = false;
            SW.SWCntrlsClear(this);
            CmbFirstType_SelectedIndexChanged(sender, e);
            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtEmpType.Clear();
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            CmbEmpcat.SelectedIndex = -1;
        }

        private void PunchReport_Activated(object sender, EventArgs e)
        {

        }

        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbFirstType_SelectedIndexChanged(object sender, EventArgs e)
        {
            ChkOT.Visible = false;
            if (CmbFirstType.Text == "DateWise")
            {
                TxtDate.Visible = true;
                LblDate.Visible = true;
                //CmbDepartment.Visible = true;
                TxtDeptName.Visible = true;
                TxtDeptCode.Visible = true;
                LblDate.Visible = true;
                LblDept.Visible = true;
                TxtDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FromDtp.Visible = false;
                ToDtp.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                LblS3.Visible = false;
                LblS4.Visible = false;
                LblYear.Visible = false;
                TxtYear.Visible = false;
                lblemptype.Visible = false;
                ///    ///
                TxtFromDt.Visible = false;
                TxtToDt.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblEmpl.Visible = false;
                LblFrmDt.Visible = false;
                LblToDt.Visible = false;
                dateTimePicker1.Visible = true;
                //LblType.Visible = true;
               // label1.Visible = false;
 
                TxtFromDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;

            }
            else if (CmbFirstType.Text == "EmployeeWise")
            {
                //LblType.Visible = false;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                //CmbDepartment.Visible = false;
                TxtDeptName.Visible = false;
                TxtDeptCode.Visible = false;
                LblDate.Visible = false;
                LblDept.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                LblS3.Visible = false;
                LblS4.Visible = false;
                LblYear.Visible = false;
                TxtYear.Visible = false;
                lblemptype.Visible = false;
                ///    ///
                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                TxtEmployeeCode.Visible = true;
                TxtEmployeeName.Visible = true;
                LblEmpl.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                FromDtp.Visible = true;
                ToDtp.Visible = true;
                label1.Visible = true;
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;
            }

            else if (CmbFirstType.Text == "Attendance Register" || CmbFirstType.Text == "Late Coming" || CmbFirstType.Text == "Punch Missing" || CmbFirstType.Text == "Early Out")
            {
                //LblType.Visible = false;

                if (CmbFirstType.Text == "Attendance Register")
                {
                    ChkOT.Visible = true;
                    LblFilterBy.Visible = true;
                    CmbFilterBy.Visible = true;

                    CmbMonth.Visible = true;
                    LblMonth.Visible = true;
                    TxtYear.Visible = true;
                    LblYear.Visible = true;
                }
                else
                {
                    ChkOT.Visible = false;
                    LblFilterBy.Visible = false;
                    CmbFilterBy.Visible = false;

                    CmbMonth.Visible = true;
                    LblMonth.Visible = true;
                    TxtYear.Visible = true;
                    LblYear.Visible = true;
                }

                TxtDate.Visible = false;
                LblDate.Visible = false;
                //CmbDepartment.Visible = false;
                TxtDeptName.Visible = true;
                TxtDeptCode.Visible = true;
                LblDate.Visible = false;
                LblDept.Visible = false;
                TxtFromDt.Visible = false;
                TxtToDt.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblEmpl.Visible = false;
                LblFrmDt.Visible = false;
                LblToDt.Visible = false;
                FromDtp.Visible = false;
                ToDtp.Visible = false;
                dateTimePicker1.Visible = false;
                label1.Visible = false;
                LblEmpl.Visible = true;
                /// true///
                LblMonth.Visible = true;
                CmbMonth.Visible = true;
                LblS3.Visible = true;
                LblS4.Visible = true;
                LblYear.Visible = true;
                TxtYear.Visible = true;  
                lblemptype.Visible = true;

                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                FromDtp.Visible = true;
                ToDtp.Visible = true;

                //CmbMonth.Visible = false;
                //LblMonth.Visible = false;
                //TxtYear.Visible = false;
                //LblYear.Visible = false;

            }

            if (CmbFirstType.Text == "Permission Details")
            {
                TxtYear.Visible = false;
                LblYear.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                label3.Visible = false;
                CmbEmpcat.Visible = false;
                label5.Visible = false;
                TxtContractCode.Visible = false;
                TxtContractName.Visible = false;
                label1.Visible = false;
                TxtEmpType.Visible=false;
                label2.Visible = false;
                TxtHalfPresent.Visible = false;
                LblPre.Visible = false;
                LblPre.Visible = false;
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;

                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                FromDtp.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                ToDtp.Visible = true;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                dateTimePicker1.Visible = false;



            }
            if (CmbFirstType.Text == "PresentEmpDetails")
            {
                TxtYear.Visible = false;
                LblYear.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                label3.Visible = false;
                CmbEmpcat.Visible = false;
                label5.Visible = false;
                TxtContractCode.Visible = false;
                TxtContractName.Visible = false;
                label1.Visible = false;
                TxtEmpType.Visible = false;
                label2.Visible = false;
                TxtHalfPresent.Visible = false;
                LblPre.Visible = false;
                LblPre.Visible = false;
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblDate.Visible = false;
                TxtDate.Visible = false;
                dateTimePicker1.Visible = false;


                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                FromDtp.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                ToDtp.Visible = true;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                dateTimePicker1.Visible = false;


            }
            if (CmbFirstType.Text == "Leave details")
            {
                TxtYear.Visible = false;
                LblYear.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                label3.Visible = false;
                CmbEmpcat.Visible = false;
                label5.Visible = false;
                TxtContractCode.Visible = false;
                TxtContractName.Visible = false;
                label1.Visible = false;
                TxtEmpType.Visible = false;
                label2.Visible = false;
                TxtHalfPresent.Visible = false;
                LblPre.Visible = false;
                LblPre.Visible = false;
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblDate.Visible = false;
                TxtDate.Visible = false;
                dateTimePicker1.Visible = false;

                TxtFromDt.Visible = true;
                TxtToDt.Visible = true;
                FromDtp.Visible = true;
                LblFrmDt.Visible = true;
                LblToDt.Visible = true;
                ToDtp.Visible = true;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                dateTimePicker1.Visible = false;


            }

            if (CmbFirstType.Text == "Un-PunchDetails")
            {
                TxtYear.Visible = false;
                LblYear.Visible = false;
                LblMonth.Visible = false;
                CmbMonth.Visible = false;
                label3.Visible = false;
                CmbEmpcat.Visible = false;
                label5.Visible = false;
                TxtContractCode.Visible = false;
                TxtContractName.Visible = false;
                label1.Visible = false;
                TxtEmpType.Visible = false;
                label2.Visible = false;
                TxtHalfPresent.Visible = false;
                LblPre.Visible = false;
                LblPre.Visible = false;
                LblFilterBy.Visible = false;
                CmbFilterBy.Visible = false;

                TxtFromDt.Visible = false;
                TxtToDt.Visible = false;
                FromDtp.Visible = false;
                LblFrmDt.Visible = false;
                LblToDt.Visible = false;
                ToDtp.Visible = false;
                TxtDate.Visible = true;
                LblDate.Visible = true;
                dateTimePicker1.Visible = true;



            }

        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Employee");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
            FrmV.ShowDialog(this);
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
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
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FromDtp_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDt.Text = Convert.ToDateTime(FromDtp.Text).ToString("dd/MM/yyyy");
        }

        private void ToDtp_ValueChanged(object sender, EventArgs e)
        {
            TxtToDt.Text = Convert.ToDateTime(ToDtp.Text).ToString("dd/MM/yyyy");
        }

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
        }

        private void cboEmpType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void PunchReport_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void chart1_Click(object sender, EventArgs e)
        {

        }

        private void TxtDeptName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtHalfPresent_TextChanged(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ContractWorker");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
            FrmV.ShowDialog(this);
        }

        private void TxtContractCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                   
                        Callsearch("ContractWorker");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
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

        private void TxtContractCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                
            }
            e.Handled = true;
        }

        private void CmbEmpcat_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtDeptCode.Clear();
            TxtDeptName.Clear();
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            TxtEmpType.Clear();
        }

        private void TxtEmpType_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EmpType");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
            FrmV.ShowDialog(this);
        }

        private void TxtEmpType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("EmpType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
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

        private void TxtEmpType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {

                Callsearch("EmpType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
            e.Handled = true;
        }
    }
}
