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
    public partial class AttendanceRegister : Form
    {
        Blayer bl = new Blayer();
        DataTable dt = new DataTable();
        SqlConnection con;
        SWOTCommon SW = new SWOTCommon();
        SqlCommand cmd;
        DataTable DtAllocate1 = new DataTable();
        public AttendanceRegister()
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
                case "Department":
                    SW.SWComSearch("Select distinct a.DepartmentCode,DepartmentName from tbl_SalaryProcess a, Tbl_DepartmentMaster b  WHERE a.DepartmentCode=b.DepartmentCode", "Department", "a.DepartmentCode", "DepartmentName", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


                case "Employee":
                    if (cboEmpType.Text == "Employee")
                    {
                        SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName   from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b  where a.WorkingStatus='Active' and   a.EmployeeType in ('PERMANENT','TRAINEE','WORKER') and a.DepartmentCode=b.DepartmentCode", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "DepartmentName", "Department Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName   from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b  where WorkingStatus='Active' and EmployeeType in ('CONTRACT')", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "DepartmentName", "Department Name", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "Contract":
                    SW.SWComSearch("Select distinct a.ContractCode,a.VendorName from Tbl_ContractWorker a,tbl_employeemaster b  WHERE a.contractcode=b.contractcode", "Contract", "a.ContractCode", "a.VendorName", this, "where", "Contract Code", "Contract Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbDepartment.Text == "DepartmentWise")
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                FrmV.ShowDialog(this);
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
                        if (CmbDepartment.Text == "DepartmentWise")
                        {
                            Callsearch("Department");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                            FrmV.ShowDialog(this);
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
                    if (CmbDepartment.Text == "DepartmentWise")
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                        FrmV.ShowDialog(this);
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

                case "Contract":
                    TxtConCode.Text = FrmView.listvar;
                    TxtConName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                FillData();
                this.Cursor = Cursors.WaitCursor;

                if (CmbType.Text!="")
                {

                    if (CmbType.Text == "PUNCH REGISTER")
                    {
                        if (CmbEmpType.Text == "")
                        {
                            MessageBox.Show("Employee Type Should not be empty");
                            return;
                        }
                        if (CmbEmpType.Text == "CONTRACT")
                        {
                            if (TxtConName.Text == "")
                            {
                                MessageBox.Show("Contract Name Should not be empty");
                                return;
                            }
                        }

                        PunchReport();
                        this.Cursor = Cursors.Default;
                        return;
                    }

                    if (CmbType.Text == "ATTENDANCE REGISTER")
                    {
                        if (CmbFirstType.Text == "EmployeeWise")
                        {
                            if (cboEmpType.Text == "")
                            {
                                MessageBox.Show("Employee Type Should Be Must");
                                return;
                            }
                        }
                        if (CmbMonth.Text == "")
                        {
                            MessageBox.Show("Month Should not Empty");
                            return;
                        }
                        if (TxtYear.Text == "")
                        {
                            MessageBox.Show("Year Should not Empty");
                            return;
                        }

                        if (CmbFirstType.Text == "Attendance Register")
                        {
                            //if (Cmpemptype.Text == "")
                            //{
                            //    MessageBox.Show("Employee Type Should Be Must");
                            //    return;
                            //}
                        }


                        //    int TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0;
                        double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0, totPaid = 0;
                        String Count = "";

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

                        Cmpemptype.SelectedIndex = 0;
                        if (CmbFirstType.Text == "Attendance Register")
                        {
                            if (CmbMonth.Text != "")
                            {
                                c1FlexGrid1.Cols.Frozen = 3;
                                c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                c1FlexGrid1.Rows.Count = 2;
                                c1FlexGrid1.Rows.Fixed = 2;
                                c1FlexGrid1.Cols.Count = 12;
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
                                c1FlexGrid1.Cols[8].AllowMerging = true;
                                c1FlexGrid1.Cols[9].AllowMerging = true;

                                c1FlexGrid1[0, 0] = "SL.No.";
                                c1FlexGrid1[1, 0] = "SL.No.";

                                c1FlexGrid1[0, 1] = "Employee Type ";
                                c1FlexGrid1[1, 1] = "Employee Type ";

                                c1FlexGrid1[0, 2] = "Employee Code";
                                c1FlexGrid1[1, 2] = "Employee Code";

                                c1FlexGrid1[0, 3] = "Employee Name";
                                c1FlexGrid1[0, 3] = "Employee Name";


                                c1FlexGrid1[0, 4] = "Department Name";
                                c1FlexGrid1[1, 4] = "Department Name";

                                c1FlexGrid1[0, 5] = "Designation";
                                c1FlexGrid1[1, 5] = "Designation";

                                c1FlexGrid1[0, 6] = "Working Location";
                                c1FlexGrid1[1, 6] = "Working Location";



                                TxtPresent.Visible = true;
                                TxtAbsent.Visible = true;
                                LblPre.Visible = true;
                                lblAbs.Visible = true;
                                int monthDays = 0;
                                DataTable Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "DayCount", "", DtAllocate1);
                                if (Data.Rows.Count > 0)
                                {
                                    monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                                }

                                DataTable Data1 = bl.SelectForm25("AttendReg", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "AttendRegDay", "", DtAllocate1);
                                //if (Data.Rows.Count > 1)
                                //{
                                //    monthDays = Convert.ToInt16(Data.Rows[0]["EmployeeCode"].ToString());
                                //}
                                c1FlexGrid1.Cols.Add(monthDays);
                                ///Dates///
                                ///
                                c1FlexGrid1.Cols[monthDays + 7].AllowMerging = true;
                                c1FlexGrid1[0, monthDays + 7] = "Total Days";
                                c1FlexGrid1[1, monthDays + 7] = "Total Days";

                                c1FlexGrid1.Cols[monthDays + 8].AllowMerging = true;
                                c1FlexGrid1[0, monthDays + 8] = "No.of days Present";
                                c1FlexGrid1[1, monthDays + 8] = "No.of days Present";

                                c1FlexGrid1.Cols[monthDays + 9].AllowMerging = true;
                                c1FlexGrid1[0, monthDays + 9] = "No.of days Absent";
                                c1FlexGrid1[1, monthDays + 9] = "No.of days Absent";

                                c1FlexGrid1.Cols[monthDays + 10].AllowMerging = true;
                                c1FlexGrid1[0, monthDays + 10] = "No.of Holidays";
                                c1FlexGrid1[1, monthDays + 10] = "No.of Holidays";

                                c1FlexGrid1.Cols[monthDays + 11].AllowMerging = true;
                                c1FlexGrid1[0, monthDays + 11] = "Paid Holidays";
                                c1FlexGrid1[1, monthDays + 11] = "Paid Holidays";

                                for (int i = 0; i < Data1.Rows.Count; i++)
                                {
                                    c1FlexGrid1[0, i + 7] = "Dates";
                                    c1FlexGrid1.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                    c1FlexGrid1[1, i + 7] = Data1.Rows[i]["Date"].ToString(); ;
                                    c1FlexGrid1.AutoSizeCols();
                                    c1FlexGrid1.Cols[i + 7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                }
                                c1FlexGrid1.Rows.Count = 2;
                                DataTable DtEmp1 = new DataTable();
                                if (DtAllocate1.Rows.Count > 0)
                                {
                                    DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "EmployeeAttendance", "", DtAllocate1);
                                }
                                else
                                {
                                    MessageBox.Show("Please Select the Location");
                                }
                                if (MdlAuto.UserProfileActivated == 1)
                                {
                                    var Results = from row in DtEmp1.AsEnumerable()
                                                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    DtEmp1 = Found;
                                }
                                if (DtEmp1.Rows.Count > 0)
                                {

                                    for (int i = 0; i < DtEmp1.Rows.Count; i++)
                                    {
                                        c1FlexGrid1.Rows.Add();
                                        c1FlexGrid1[i + 2, 0] = (i + 1).ToString();
                                        c1FlexGrid1[i + 2, 1] = DtEmp1.Rows[i]["EmployeeType"].ToString();
                                        c1FlexGrid1[i + 2, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                        c1FlexGrid1[i + 2, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                                        c1FlexGrid1[i + 2, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();

                                        c1FlexGrid1[i + 2, 5] = DtEmp1.Rows[i]["DesignationName"].ToString();
                                        c1FlexGrid1[i + 2, 6] = DtEmp1.Rows[i]["WorkingLocation"].ToString();

                                    }

                                }
                                DataTable Count1 = new DataTable();
                                Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Count", "", DtAllocate1);
                                if (Count1.Rows.Count > 0)
                                {
                                    Count = Count1.Rows[0]["CountDays"].ToString();
                                }
                                DataTable dtDate = new DataTable();
                                dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "AtteDates", "", DtAllocate1);

                                for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                                {
                                    totPre = 0;
                                    totabs = 0;
                                    totholi = 0;
                                    totPaid = 0;
                                    for (int i = 1; i <= monthDays; i++)
                                    {
                                        var Results1 = from row in dtDate.AsEnumerable()
                                                       where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[j, 2])) && (Convert.ToDateTime(row.Field<DateTime>("attendancedate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                       select row;
                                        DataTable Found1 = new DataTable();
                                        if (Results1.Any())
                                        {
                                            Found1 = Results1.CopyToDataTable();
                                        }
                                        if (Found1.Rows.Count > 0)
                                        {
                                            if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Present")
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                                {
                                                    c1FlexGrid1[j, i + 6] = "X";
                                                    totPre++;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent++;
                                                }
                                                else
                                                {

                                                    c1FlexGrid1[j, i + 6] = "X/" + Found1.Rows[0]["ifhalfday"] + "";
                                                    totPre += 0.5;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent += 0.5;
                                                    if (Found1.Rows[0]["ifhalfday"] != null)
                                                    {
                                                        if (Found1.Rows[0]["ifhalfday"].ToString() != "")
                                                        {
                                                            if ((Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "CL") || (Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "EL") || (Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "CO") || (Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "SL"))
                                                            {
                                                                totPaid += 0.5;
                                                                c1FlexGrid1[j, monthDays + 11] = totPaid;

                                                            }
                                                            else if (Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "Absent")
                                                            {
                                                                totabs += 0.5;
                                                                c1FlexGrid1[j, monthDays + 9] = totabs;
                                                                TotalAbsent += 0.5;
                                                            }
                                                            else if (Convert.ToString(Found1.Rows[0]["ifhalfday"]) == "OD")
                                                            {
                                                                totPre += 0.5;
                                                                c1FlexGrid1[j, monthDays + 8] = totPre;
                                                                TotalPresent += 0.5;
                                                            }
                                                        }
                                                        else
                                                        {
                                                            c1FlexGrid1[j, i + 6] = "X/A";
                                                        }
                                                    }
                                                    else
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X/A";

                                                    }
                                                }
                                            }
                                            else if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "Absent")
                                            {
                                                c1FlexGrid1[j, i + 6] = "A";
                                                totabs++;
                                                TotalAbsent++;
                                                c1FlexGrid1[j, monthDays + 9] = totabs;
                                            }


                                            else
                                            {
                                                c1FlexGrid1[j, i + 6] = Found1.Rows[0]["AttendanceStatus"].ToString();
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "Present") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "WO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "HO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "OD") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "CL") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "EL") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "CO") && (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) != "SL"))
                                                {
                                                    totabs++;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent++;
                                                }
                                                if (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "OD")
                                                {
                                                    totPre++;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent++;
                                                }
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "WO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "HO"))
                                                {
                                                    totholi++;
                                                    c1FlexGrid1[j, monthDays + 10] = totholi;
                                                }
                                                if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "SL"))
                                                {
                                                    totPaid++;
                                                    c1FlexGrid1[j, monthDays + 11] = totPaid;
                                                }
                                            }

                                        }
                                        c1FlexGrid1[j, monthDays + 7] = Count;
                                    }
                                }

                                #region Old_Code

                                //int l = 0;
                                //for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                                //{
                                //    dtDate = bl.SelectForm25(c1FlexGrid1[j, 1].ToString(), Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Dates");
                                //    totPre = 0;
                                //    totabs = 0;
                                //    totholi = 0;
                                //    if (dtDate.Rows.Count > 0)
                                //    {
                                //        string da = Convert.ToDateTime(dtDate.Rows[0]["attendancedate"]).ToString("dd");
                                //        int da1 = Convert.ToInt32(da);
                                //        if (da1 == 26)
                                //        {
                                //            for (int k = 0; k < dtDate.Rows.Count; k++)
                                //            {
                                //                if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Present")
                                //                {
                                //                    c1FlexGrid1[j, k + 5] = "X";
                                //                    totPre++;
                                //                    c1FlexGrid1[j, monthDays + 5] = totPre;
                                //                    TotalPresent++;
                                //                }
                                //                else if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Absent")
                                //                {
                                //                    c1FlexGrid1[j, k + 5] = "A";

                                //                    //TotalAbsent++;
                                //                }
                                //                else
                                //                {
                                //                    c1FlexGrid1[j, k + 5] = dtDate.Rows[k]["AttendanceStatus"].ToString();
                                //                    if ((Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "Present") && (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "WO") && (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "HO"))
                                //                    {
                                //                        totabs++;
                                //                        c1FlexGrid1[j, monthDays + 6] = totabs;
                                //                        TotalAbsent++;
                                //                    }
                                //                    if ((Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "WO") || (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "HO"))
                                //                    {
                                //                        totholi++;
                                //                        c1FlexGrid1[j, monthDays + 7] = totholi;
                                //                    }

                                //                }
                                //            }
                                //        }
                                //        else
                                //        {
                                //            for (int k = 0; k < dtDate.Rows.Count; k++)
                                //            {
                                //                if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Present")
                                //                {
                                //                    c1FlexGrid1[j, k + 5 + da1 - 1] = "X";
                                //                    TotalPresent++;
                                //                    totPre++;
                                //                    c1FlexGrid1[j, monthDays + 5] = totPre;
                                //                }
                                //                else if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Absent")
                                //                {
                                //                    c1FlexGrid1[j, k + 5 + da1 - 1] = "A";
                                //                    TotalAbsent++;
                                //                }
                                //                else
                                //                {
                                //                    c1FlexGrid1[j, k + 5 + da1 - 1] = dtDate.Rows[k]["AttendanceStatus"].ToString();
                                //                    if ((Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "Present") && (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "WO") && (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) != "HO"))
                                //                    {
                                //                        totabs++;
                                //                        c1FlexGrid1[j, monthDays + 6] = totabs;
                                //                        TotalAbsent++;
                                //                    }
                                //                    if ((Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "WO") || (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "HO"))
                                //                    {
                                //                        totholi++;
                                //                        c1FlexGrid1[j, monthDays + 7] = totholi;
                                //                    }

                                //                }
                                //            }
                                //        }
                                //    }
                                //    //l++;
                                //    c1FlexGrid1.AutoSizeCols();
                                //    SW.SWRowHeaderNoComp(c1FlexGrid1);
                                //}

                                #endregion
                                TxtAbsent.Text = TotalAbsent.ToString();
                                TxtPresent.Text = TotalPresent.ToString();
                            }
                            else
                            {
                                MessageBox.Show("Please select month", SW.strCompanyName);
                            }

                        }
                    }
                    else if (CmbType.Text == "PUNCH REGISTER")
                    {
                        if (CmbEmpType.Text == "")
                        {
                            MessageBox.Show("Employee Type Should not be empty");
                            return;
                        }
                        if (CmbEmpType.Text == "CONTRACT")
                        {
                            if (TxtConName.Text == "")
                            {
                                MessageBox.Show("Contract Name Should not be empty");
                                return;
                            }
                        }

                        if (CmbEmpType.Text == "EMPLOYEE")
                        {
                            if (RbtnMonthWise.Checked == true)
                            {


                                double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0, totPaid = 0;
                                String Count = "";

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

                                Cmpemptype.SelectedIndex = 0;
                                if (CmbMonth.Text != "")
                                {
                                    c1FlexGrid1.Cols.Frozen = 3;
                                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                    c1FlexGrid1.Rows.Count = 2;
                                    c1FlexGrid1.Rows.Fixed = 2;
                                    c1FlexGrid1.Cols.Count = 11;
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
                                    c1FlexGrid1.Cols[8].AllowMerging = true;
                                    c1FlexGrid1.Cols[9].AllowMerging = true;

                                    c1FlexGrid1[0, 0] = "SL.No.";
                                    c1FlexGrid1[1, 0] = "SL.No.";

                                    c1FlexGrid1[0, 1] = "Employee Type ";
                                    c1FlexGrid1[1, 1] = "Employee Type ";

                                    c1FlexGrid1[0, 2] = "Employee Code";
                                    c1FlexGrid1[1, 2] = "Employee Code";

                                    c1FlexGrid1[0, 3] = "Employee Name";
                                    c1FlexGrid1[0, 3] = "Employee Name";


                                    c1FlexGrid1[0, 4] = "Department Name";
                                    c1FlexGrid1[1, 4] = "Department Name";

                                    c1FlexGrid1[0, 5] = "Designation";
                                    c1FlexGrid1[1, 5] = "Designation";

                                    c1FlexGrid1[0, 6] = "Working Location";
                                    c1FlexGrid1[1, 6] = "Working Location";



                                    TxtPresent.Visible = true;
                                    TxtAbsent.Visible = true;
                                    LblPre.Visible = true;
                                    lblAbs.Visible = true;
                                    int monthDays = 0;
                                    DataTable Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "DayCount", "", DtAllocate1);
                                    if (Data.Rows.Count > 0)
                                    {
                                        monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                                    }

                                    DataTable Data1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Day", "", DtAllocate1);
                                    //if (Data.Rows.Count > 1)
                                    //{
                                    //    monthDays = Convert.ToInt16(Data.Rows[0]["EmployeeCode"].ToString());
                                    //}
                                    c1FlexGrid1.Cols.Add(monthDays);
                                    ///Dates///
                                    ///
                                    c1FlexGrid1.Cols[monthDays + 7].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 7] = "Total Days";
                                    c1FlexGrid1[1, monthDays + 7] = "Total Days";

                                    c1FlexGrid1.Cols[monthDays + 8].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 8] = "No.of days Present";
                                    c1FlexGrid1[1, monthDays + 8] = "No.of days Present";

                                    c1FlexGrid1.Cols[monthDays + 9].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 9] = "No.of days Absent";
                                    c1FlexGrid1[1, monthDays + 9] = "No.of days Absent";

                                    c1FlexGrid1.Cols[monthDays + 10].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 10] = "No.of Holidays";
                                    c1FlexGrid1[1, monthDays + 10] = "No.of Holidays";

                                    //c1FlexGrid1.Cols[monthDays + 11].AllowMerging = true;
                                    //c1FlexGrid1[0, monthDays + 11] = "Paid Holidays";
                                    //c1FlexGrid1[1, monthDays + 11] = "Paid Holidays";

                                    for (int i = 0; i < Data1.Rows.Count; i++)
                                    {
                                        c1FlexGrid1[0, i + 7] = "Dates";
                                        c1FlexGrid1.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                        c1FlexGrid1[1, i + 7] = Data1.Rows[i]["Date"].ToString(); ;
                                        c1FlexGrid1.AutoSizeCols();
                                        c1FlexGrid1.Cols[i + 7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                    }
                                    c1FlexGrid1.Rows.Count = 2;
                                    DataTable DtEmp1 = new DataTable();

                                    if (CmbEmpType.Text == "EMPLOYEE")
                                    {
                                        DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchEmployee", "", DtAllocate1);
                                    }
                                    else if (CmbEmpType.Text == "CONTRACT")
                                    {
                                        DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchContract", TxtConCode.Text, DtAllocate1);
                                    }
                                    if (MdlAuto.UserProfileActivated == 1)
                                    {
                                        var Results = from row in DtEmp1.AsEnumerable()
                                                      where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                      select row;
                                        DataTable Found = new DataTable();
                                        if (Results.Any())
                                        {
                                            Found = Results.CopyToDataTable();
                                        }
                                        DtEmp1 = Found;
                                    }
                                    if (DtEmp1.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                                        {
                                            c1FlexGrid1.Rows.Add();
                                            c1FlexGrid1[i + 2, 0] = (i + 1).ToString();
                                            c1FlexGrid1[i + 2, 1] = DtEmp1.Rows[i]["EmployeeType"].ToString();
                                            c1FlexGrid1[i + 2, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                            c1FlexGrid1[i + 2, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                                            c1FlexGrid1[i + 2, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();
                                            c1FlexGrid1[i + 2, 5] = DtEmp1.Rows[i]["DesignationName"].ToString();
                                            c1FlexGrid1[i + 2, 6] = DtEmp1.Rows[i]["WorkingLocation"].ToString();

                                        }

                                    }
                                    DataTable Count1 = new DataTable();
                                    Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Count", "", DtAllocate1);
                                    if (Count1.Rows.Count > 0)
                                    {
                                        Count = Count1.Rows[0]["CountDays"].ToString();
                                    }
                                    DataTable dtDate = new DataTable();
                                    dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchDays", "", DtAllocate1);

                                    DataTable dtDate1 = new DataTable();
                                    dtDate1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchLeave", "", DtAllocate1);


                                    for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                                    {
                                        totPre = 0;
                                        totabs = 0;
                                        totholi = 0;
                                        totPaid = 0;
                                        int befCnt = 0;
                                        for (int i = 1; i <= monthDays; i++)
                                        {
                                            var Results1 = from row in dtDate.AsEnumerable()
                                                           where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[j, 2])) && (Convert.ToDateTime(row.Field<DateTime>("CHECKTIME")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                           select row;
                                            DataTable Found1 = new DataTable();
                                            if (Results1.Any())
                                            {
                                                Found1 = Results1.CopyToDataTable();
                                            }
                                            if (Found1.Rows.Count > 0)
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "Present")
                                                {

                                                    //c1FlexGrid1[j, i + 6] = "X";
                                                    //totPre++;
                                                    //c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    //TotalPresent++;

                                                    if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X";
                                                        totPre++;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent++;
                                                    }
                                                    else if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) < 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X/A";
                                                        totPre += 0.5;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent += 0.5;

                                                        totabs += 0.5;
                                                        c1FlexGrid1[j, monthDays + 9] = totabs;
                                                        TotalAbsent += 0.5;
                                                    }

                                                }
                                                else if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "PM")
                                                {
                                                    //c1FlexGrid1[j, i + 6] = "/";
                                                    //totabs++;
                                                    //TotalAbsent++;
                                                    //c1FlexGrid1[j, monthDays + 9] = totabs;

                                                    c1FlexGrid1[j, i + 6] = "X/A";
                                                    totPre += 0.5;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent += 0.5;

                                                    totabs += 0.5;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent += 0.5;
                                                }
                                            }
                                            else
                                            {

                                                var Results2 = from row in dtDate1.AsEnumerable()
                                                               where ((Convert.ToDateTime(row.Field<DateTime>("LeaveDate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                               select row;
                                                DataTable Found2 = new DataTable();
                                                if (Results2.Any())
                                                {
                                                    Found2 = Results2.CopyToDataTable();
                                                }
                                                if (Found2.Rows.Count > 0)
                                                {
                                                    if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "WO";
                                                    }
                                                    else if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "HO";
                                                    }

                                                    //if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) != "WO") && (Convert.ToString(Found2.Rows[0]["AttStatus"]) != "HO"))
                                                    //{
                                                    //    totabs++;
                                                    //    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    //    TotalAbsent++;
                                                    //}
                                                    if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO") || (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO"))
                                                    {
                                                        totholi++;
                                                        c1FlexGrid1[j, monthDays + 10] = totholi;
                                                    }
                                                    //if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "SL"))
                                                    //{
                                                    //    totPaid++;
                                                    //    c1FlexGrid1[j, monthDays + 11] = totPaid;
                                                    //}

                                                }
                                                else
                                                {
                                                    /* c1FlexGrid1[j, i + 6] = "A";

                                                     bool cnd = true;
                                                     int befCnt1 = befCnt;
                                                     while (befCnt1 <= i)
                                                     {
                                                         if (c1FlexGrid1[j, befCnt + 1 + 6] == "X" || c1FlexGrid1[j, befCnt + 1 + 6] == "X/A")
                                                         {
                                                             cnd = false;
                                                             break;
                                                         }
                                                         befCnt1++;
                                                     }
                                                     if (cnd)
                                                     {
                                                         while (befCnt <= i)
                                                         {
                                                             c1FlexGrid1[j, befCnt + 1 + 6] = "A";
                                                             befCnt++;
                                                         }
                                                     }
                                                     befCnt = i;

                                                     totabs++;
                                                     c1FlexGrid1[j, monthDays + 9] = totabs;
                                                     TotalAbsent++;*/

                                                    c1FlexGrid1[j, i + 6] = "A";

                                                    bool cnd = true;
                                                    int befCnt1 = befCnt;
                                                    while (befCnt1 <= i)
                                                    {
                                                        if (c1FlexGrid1[j, befCnt + 1 + 6] == "X" || c1FlexGrid1[j, befCnt + 1 + 6] == "X/A")
                                                        {
                                                            cnd = false;
                                                            break;
                                                        }
                                                        befCnt1++;
                                                    }
                                                    if (cnd)
                                                    {
                                                        while (befCnt <= i)
                                                        {
                                                            if ((c1FlexGrid1[j, befCnt + 1 + 6] == "WO" || c1FlexGrid1[j, befCnt + 1 + 6] == "HO") && (c1FlexGrid1[j, befCnt + 1 + 6] == "A" || c1FlexGrid1[j, befCnt + 2 + 6] == "A"))
                                                            {
                                                                c1FlexGrid1[j, befCnt + 1 + 6] = "A";
                                                                totholi--;
                                                            }
                                                            befCnt++;
                                                        }
                                                    }
                                                    befCnt = i;
                                                    totabs++;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent++;
                                                }
                                            }
                                        }
                                        c1FlexGrid1[j, monthDays + 7] = Count;

                                    }



                                }
                                else
                                {
                                    MessageBox.Show("Please select month", SW.strCompanyName);
                                    return;
                                }
                                this.Cursor = Cursors.Default;
                            }

                            #region Employee-Date Wise
                            if (RbtnDateWise.Checked == true)
                            {
                                double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0, totPaid = 0;
                                String Count = "";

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

                                Cmpemptype.SelectedIndex = 0;
                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    c1FlexGrid1.Cols.Frozen = 3;
                                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                    c1FlexGrid1.Rows.Count = 2;
                                    c1FlexGrid1.Rows.Fixed = 2;
                                    c1FlexGrid1.Cols.Count = 11;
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
                                    c1FlexGrid1.Cols[8].AllowMerging = true;
                                    c1FlexGrid1.Cols[9].AllowMerging = true;

                                    c1FlexGrid1[0, 0] = "SL.No.";
                                    c1FlexGrid1[1, 0] = "SL.No.";

                                    c1FlexGrid1[0, 1] = "Employee Type ";
                                    c1FlexGrid1[1, 1] = "Employee Type ";

                                    c1FlexGrid1[0, 2] = "Employee Code";
                                    c1FlexGrid1[1, 2] = "Employee Code";

                                    c1FlexGrid1[0, 3] = "Employee Name";
                                    c1FlexGrid1[0, 3] = "Employee Name";


                                    c1FlexGrid1[0, 4] = "Department Name";
                                    c1FlexGrid1[1, 4] = "Department Name";

                                    c1FlexGrid1[0, 5] = "Designation";
                                    c1FlexGrid1[1, 5] = "Designation";

                                    c1FlexGrid1[0, 6] = "Working Location";
                                    c1FlexGrid1[1, 6] = "Working Location";



                                    TxtPresent.Visible = true;
                                    TxtAbsent.Visible = true;
                                    LblPre.Visible = true;
                                    lblAbs.Visible = true;
                                    int monthDays = 0;
                                    //DataTable Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "DayCount", "");
                                    DataTable Data = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "DayCount", "", DtAllocate1);
                                    if (Data.Rows.Count > 0)
                                    {
                                        monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                                    }
                                    if (monthDays > 31)
                                    {
                                        MessageBox.Show("Only 31 days are allowed");
                                        return;
                                    }

                                    //DataTable Data1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Day", "");
                                    DataTable Data1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "Day", "", DtAllocate1);
                                    //if (Data.Rows.Count > 1)
                                    //{
                                    //    monthDays = Convert.ToInt16(Data.Rows[0]["EmployeeCode"].ToString());
                                    //}
                                    c1FlexGrid1.Cols.Add(monthDays);
                                    ///Dates///
                                    ///
                                    c1FlexGrid1.Cols[monthDays + 7].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 7] = "Total Days";
                                    c1FlexGrid1[1, monthDays + 7] = "Total Days";

                                    c1FlexGrid1.Cols[monthDays + 8].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 8] = "No.of days Present";
                                    c1FlexGrid1[1, monthDays + 8] = "No.of days Present";

                                    c1FlexGrid1.Cols[monthDays + 9].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 9] = "No.of days Absent";
                                    c1FlexGrid1[1, monthDays + 9] = "No.of days Absent";

                                    c1FlexGrid1.Cols[monthDays + 10].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 10] = "No.of Holidays";
                                    c1FlexGrid1[1, monthDays + 10] = "No.of Holidays";

                                    //c1FlexGrid1.Cols[monthDays + 11].AllowMerging = true;
                                    //c1FlexGrid1[0, monthDays + 11] = "Paid Holidays";
                                    //c1FlexGrid1[1, monthDays + 11] = "Paid Holidays";

                                    for (int i = 0; i < Data1.Rows.Count; i++)
                                    {
                                        c1FlexGrid1[0, i + 7] = "Dates";
                                        c1FlexGrid1.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                        c1FlexGrid1[1, i + 7] = Data1.Rows[i]["Date"].ToString(); ;
                                        c1FlexGrid1.AutoSizeCols();
                                        c1FlexGrid1.Cols[i + 7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                    }
                                    c1FlexGrid1.Rows.Count = 2;
                                    DataTable DtEmp1 = new DataTable();

                                    if (CmbEmpType.Text == "EMPLOYEE")
                                    {
                                        //DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchEmployee", "");
                                        DtEmp1 = bl.SelectForm25New(Cmpemptype.Text, TxtFrom.Text, TxtTo.Text, "PunchEmployee", "", DtAllocate1);
                                    }
                                    else if (CmbEmpType.Text == "CONTRACT")
                                    {
                                        //DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchContract", TxtConCode.Text);
                                        DtEmp1 = bl.SelectForm25New(Cmpemptype.Text, TxtFrom.Text, TxtTo.Text, "PunchContract", TxtConCode.Text, DtAllocate1);
                                    }
                                    if (MdlAuto.UserProfileActivated == 1)
                                    {
                                        var Results = from row in DtEmp1.AsEnumerable()
                                                      where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                      select row;
                                        DataTable Found = new DataTable();
                                        if (Results.Any())
                                        {
                                            Found = Results.CopyToDataTable();
                                        }
                                        DtEmp1 = Found;
                                    }
                                    if (DtEmp1.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                                        {
                                            c1FlexGrid1.Rows.Add();
                                            c1FlexGrid1[i + 2, 0] = (i + 1).ToString();
                                            c1FlexGrid1[i + 2, 1] = DtEmp1.Rows[i]["EmployeeType"].ToString();
                                            c1FlexGrid1[i + 2, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                            c1FlexGrid1[i + 2, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                                            c1FlexGrid1[i + 2, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();
                                            c1FlexGrid1[i + 2, 5] = DtEmp1.Rows[i]["DesignationName"].ToString();
                                            c1FlexGrid1[i + 2, 6] = DtEmp1.Rows[i]["WorkingLocation"].ToString();

                                        }

                                    }
                                    DataTable Count1 = new DataTable();
                                    //Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Count", "");
                                    Count1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "Count", "", DtAllocate1);
                                    if (Count1.Rows.Count > 0)
                                    {
                                        Count = Count1.Rows[0]["CountDays"].ToString();
                                    }
                                    DataTable dtDate = new DataTable();
                                    //dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchDays", "");
                                    dtDate = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "PunchDays", "", DtAllocate1);

                                    DataTable dtDate1 = new DataTable();
                                    //dtDate1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchLeave", "");
                                    dtDate1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "PunchLeave", "", DtAllocate1);


                                    for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                                    {
                                        totPre = 0;
                                        totabs = 0;
                                        totholi = 0;
                                        totPaid = 0;
                                        int befCnt = 0;
                                        for (int i = 1; i <= monthDays; i++)
                                        {
                                            var Results1 = from row in dtDate.AsEnumerable()
                                                           where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[j, 2])) && (Convert.ToDateTime(row.Field<DateTime>("CHECKTIME")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                           select row;
                                            DataTable Found1 = new DataTable();
                                            if (Results1.Any())
                                            {
                                                Found1 = Results1.CopyToDataTable();
                                            }
                                            if (Found1.Rows.Count > 0)
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "Present")
                                                {

                                                    //c1FlexGrid1[j, i + 6] = "X";
                                                    //totPre++;
                                                    //c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    //TotalPresent++;

                                                    if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X";
                                                        totPre++;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent++;
                                                    }
                                                    else if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) < 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X/A";
                                                        totPre += 0.5;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent += 0.5;

                                                        totabs += 0.5;
                                                        c1FlexGrid1[j, monthDays + 9] = totabs;
                                                        TotalAbsent += 0.5;
                                                    }

                                                }
                                                else if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "PM")
                                                {
                                                    //c1FlexGrid1[j, i + 6] = "/";
                                                    //totabs++;
                                                    //TotalAbsent++;
                                                    //c1FlexGrid1[j, monthDays + 9] = totabs;

                                                    c1FlexGrid1[j, i + 6] = "X/A";
                                                    totPre += 0.5;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent += 0.5;

                                                    totabs += 0.5;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent += 0.5;
                                                }
                                            }
                                            else
                                            {

                                                var Results2 = from row in dtDate1.AsEnumerable()
                                                               where ((Convert.ToDateTime(row.Field<DateTime>("LeaveDate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                               select row;
                                                DataTable Found2 = new DataTable();
                                                if (Results2.Any())
                                                {
                                                    Found2 = Results2.CopyToDataTable();
                                                }
                                                if (Found2.Rows.Count > 0)
                                                {
                                                    if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "WO";


                                                        //if (c1FlexGrid1[j, i + 6 - 1] == "A")
                                                        //{
                                                        //    //for (i = 0; i < dtDate1.Rows.Count; i++)
                                                        //    //{
                                                        //    //    if(c1FlexGrid1[j, i + 6 + i] == "A")
                                                        //    //    {
                                                        //    c1FlexGrid1[j, i + 6] = "A";
                                                        //  //  }
                                                        //    //}
                                                        //    //c1FlexGrid1[j, i + 6] = "A";
                                                        //}
                                                    }
                                                    else if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "HO";

                                                        //if (c1FlexGrid1[j, i + 6] == "A")
                                                        //{
                                                        //    string dt = (Convert.ToInt16(c1FlexGrid1[1, i + 6]) + 100).ToString().Substring(1, 2);
                                                        //    string dat = dt + TxtFrom.Text.Substring(2, TxtFrom.Text.Length - 2);
                                                        //    DateTime dt1 = Convert.ToDateTime(dat);
                                                        //    if (dt1.DayOfWeek == DayOfWeek.Monday)
                                                        //    {
                                                        //        if (c1FlexGrid1[j, i + 6 - 2] == "A")
                                                        //            c1FlexGrid1[j, i + 6] = "A";
                                                        //    }
                                                        //}
                                                    }
                                                    //if (c1FlexGrid1[j, i + 6 - i] == "A" && c1FlexGrid1[j, i + 6 + i] == "A")
                                                    //{
                                                    //    c1FlexGrid1[j, i + 6] = "A";
                                                    //}

                                                    //if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) != "WO") && (Convert.ToString(Found2.Rows[0]["AttStatus"]) != "HO"))
                                                    //{
                                                    //    totabs++;
                                                    //    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    //    TotalAbsent++;
                                                    //}
                                                    if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO") || (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO"))
                                                    {
                                                        totholi++;
                                                        c1FlexGrid1[j, monthDays + 10] = totholi;
                                                    }
                                                    //if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "SL"))
                                                    //{
                                                    //    totPaid++;
                                                    //    c1FlexGrid1[j, monthDays + 11] = totPaid;
                                                    //}

                                                }
                                                else
                                                {
                                                    /*c1FlexGrid1[j, i + 6] = "A";

                                                    //if (c1FlexGrid1[j, i + 6] == "A")
                                                    //{
                                                    //    string dt = (Convert.ToInt16(c1FlexGrid1[1, i + 6]) + 100).ToString().Substring(1, 2);
                                                    //    string dat = dt + TxtFrom.Text.Substring(2, TxtFrom.Text.Length - 2);
                                                    //    DateTime dt1 = Convert.ToDateTime(dat);
                                                    //    if (dt1.DayOfWeek == DayOfWeek.Monday)
                                                    //    {
                                                    //        if (c1FlexGrid1[j, i + 6 - 3] == "A")
                                                    //        {
                                                    //            c1FlexGrid1[j, i + 6 - 1] = "A";
                                                    //            c1FlexGrid1[j, i + 6 - 2] = "A";
                                                    //        }
                                                    //    }
                                                    //}
                                                    bool cnd = true;
                                                    int befCnt1 = befCnt;
                                                    while (befCnt1 <= i)
                                                    {
                                                        if (c1FlexGrid1[j, befCnt + 1 + 6] == "X" || c1FlexGrid1[j, befCnt + 1 + 6] == "X/A")
                                                        {
                                                            cnd = false;
                                                            break;
                                                        }
                                                        befCnt1++;
                                                    }
                                                    if (cnd)
                                                    {
                                                        while (befCnt <= i)
                                                        {
                                                            c1FlexGrid1[j, befCnt + 1 + 6] = "A";
                                                            befCnt++;
                                                        }
                                                    }
                                                    befCnt = i;
                                                    //if()
                                                    totabs++;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent++;*/
                                                    c1FlexGrid1[j, i + 6] = "A";

                                                    bool cnd = true;
                                                    int befCnt1 = befCnt;
                                                    while (befCnt1 <= i)
                                                    {
                                                        if (c1FlexGrid1[j, befCnt + 1 + 6] == "X" || c1FlexGrid1[j, befCnt + 1 + 6] == "X/A")
                                                        {
                                                            cnd = false;
                                                            break;
                                                        }
                                                        befCnt1++;
                                                    }
                                                    if (cnd)
                                                    {
                                                        while (befCnt <= i)
                                                        {
                                                            if ((c1FlexGrid1[j, befCnt + 1 + 6] == "WO" || c1FlexGrid1[j, befCnt + 1 + 6] == "HO") && (c1FlexGrid1[j, befCnt + 1 + 6] == "A" || c1FlexGrid1[j, befCnt + 2 + 6] == "A"))
                                                            {
                                                                c1FlexGrid1[j, befCnt + 1 + 6] = "A";
                                                            }
                                                            befCnt++;
                                                        }
                                                    }
                                                    befCnt = i;
                                                    totabs++;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent++;
                                                }
                                            }
                                        }
                                        c1FlexGrid1[j, monthDays + 7] = Count;

                                    }



                                }
                                else
                                {
                                    MessageBox.Show("Please select From and To Date", SW.strCompanyName);
                                    return;
                                }
                                this.Cursor = Cursors.Default;
                            }
                            #endregion
                        }
                        else
                        {
                            double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0, totPaid = 0;
                            String Count = "";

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

                            Cmpemptype.SelectedIndex = 0;
                            if (RbtnMonthWise.Checked == true)
                            {
                                if (CmbMonth.Text != "")
                                {
                                    c1FlexGrid1.Cols.Frozen = 3;
                                    c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                    c1FlexGrid1.Rows.Count = 2;
                                    c1FlexGrid1.Rows.Fixed = 2;
                                    c1FlexGrid1.Cols.Count = 11;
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
                                    c1FlexGrid1.Cols[8].AllowMerging = true;
                                    c1FlexGrid1.Cols[9].AllowMerging = true;

                                    c1FlexGrid1[0, 0] = "SL.No.";
                                    c1FlexGrid1[1, 0] = "SL.No.";

                                    c1FlexGrid1[0, 1] = "Employee Type ";
                                    c1FlexGrid1[1, 1] = "Employee Type ";

                                    c1FlexGrid1[0, 2] = "Employee Code";
                                    c1FlexGrid1[1, 2] = "Employee Code";

                                    c1FlexGrid1[0, 3] = "Employee Name";
                                    c1FlexGrid1[0, 3] = "Employee Name";


                                    c1FlexGrid1[0, 4] = "Department Name";
                                    c1FlexGrid1[1, 4] = "Department Name";

                                    c1FlexGrid1[0, 5] = "Designation";
                                    c1FlexGrid1[1, 5] = "Designation";

                                    c1FlexGrid1[0, 6] = "Working Location";
                                    c1FlexGrid1[1, 6] = "Working Location";



                                    TxtPresent.Visible = true;
                                    TxtAbsent.Visible = true;
                                    LblPre.Visible = true;
                                    lblAbs.Visible = true;
                                    int monthDays = 0;
                                    DataTable Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractDayCount", "", DtAllocate1);
                                    if (Data.Rows.Count > 0)
                                    {
                                        monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                                    }

                                    DataTable Data1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractDay", "", DtAllocate1);
                                    //if (Data.Rows.Count > 1)
                                    //{
                                    //    monthDays = Convert.ToInt16(Data.Rows[0]["EmployeeCode"].ToString());
                                    //}
                                    c1FlexGrid1.Cols.Add(monthDays);
                                    ///Dates///
                                    ///
                                    c1FlexGrid1.Cols[monthDays + 7].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 7] = "Total Days";
                                    c1FlexGrid1[1, monthDays + 7] = "Total Days";

                                    c1FlexGrid1.Cols[monthDays + 8].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 8] = "No.of days Present";
                                    c1FlexGrid1[1, monthDays + 8] = "No.of days Present";

                                    c1FlexGrid1.Cols[monthDays + 9].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 9] = "No.of days Absent";
                                    c1FlexGrid1[1, monthDays + 9] = "No.of days Absent";

                                    c1FlexGrid1.Cols[monthDays + 10].AllowMerging = true;
                                    c1FlexGrid1[0, monthDays + 10] = "No.of Holidays";
                                    c1FlexGrid1[1, monthDays + 10] = "No.of Holidays";

                                    //c1FlexGrid1.Cols[monthDays + 11].AllowMerging = true;
                                    //c1FlexGrid1[0, monthDays + 11] = "Paid Holidays";
                                    //c1FlexGrid1[1, monthDays + 11] = "Paid Holidays";

                                    for (int i = 0; i < Data1.Rows.Count; i++)
                                    {
                                        c1FlexGrid1[0, i + 7] = "Dates";
                                        c1FlexGrid1.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                        c1FlexGrid1[1, i + 7] = Data1.Rows[i]["Date"].ToString(); ;
                                        c1FlexGrid1.AutoSizeCols();
                                        c1FlexGrid1.Cols[i + 7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                                    }
                                    c1FlexGrid1.Rows.Count = 2;
                                    DataTable DtEmp1 = new DataTable();

                                    if (CmbEmpType.Text == "CONTRACT")
                                    {
                                        DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchContract", TxtConCode.Text, DtAllocate1);
                                    }
                                    if (MdlAuto.UserProfileActivated == 1)
                                    {
                                        var Results = from row in DtEmp1.AsEnumerable()
                                                      where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                      select row;
                                        DataTable Found = new DataTable();
                                        if (Results.Any())
                                        {
                                            Found = Results.CopyToDataTable();
                                        }
                                        DtEmp1 = Found;
                                    }
                                    if (DtEmp1.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < DtEmp1.Rows.Count; i++)
                                        {
                                            c1FlexGrid1.Rows.Add();
                                            c1FlexGrid1[i + 2, 0] = (i + 1).ToString();
                                            c1FlexGrid1[i + 2, 1] = DtEmp1.Rows[i]["EmployeeType"].ToString();
                                            c1FlexGrid1[i + 2, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                                            c1FlexGrid1[i + 2, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                                            c1FlexGrid1[i + 2, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();
                                            c1FlexGrid1[i + 2, 5] = DtEmp1.Rows[i]["DesignationName"].ToString();
                                            c1FlexGrid1[i + 2, 6] = DtEmp1.Rows[i]["WorkingLocation"].ToString();

                                        }

                                    }
                                    DataTable Count1 = new DataTable();
                                    Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractCount", "", DtAllocate1);
                                    if (Count1.Rows.Count > 0)
                                    {
                                        Count = Count1.Rows[0]["CountDays"].ToString();
                                    }
                                    DataTable dtDate = new DataTable();
                                    dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractPunchDays", "", DtAllocate1);

                                    DataTable dtDate1 = new DataTable();
                                    dtDate1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractPunchLeave", "", DtAllocate1);


                                    for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                                    {
                                        totPre = 0;
                                        totabs = 0;
                                        totholi = 0;
                                        totPaid = 0;
                                        int befCnt = 0;
                                        for (int i = 1; i <= monthDays; i++)
                                        {
                                            var Results1 = from row in dtDate.AsEnumerable()
                                                           where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[j, 2])) && (Convert.ToDateTime(row.Field<DateTime>("CHECKTIME")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                           select row;
                                            DataTable Found1 = new DataTable();
                                            if (Results1.Any())
                                            {
                                                Found1 = Results1.CopyToDataTable();
                                            }
                                            if (Found1.Rows.Count > 0)
                                            {
                                                if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "Present")
                                                {
                                                    //if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                                    //{
                                                    if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X";
                                                        totPre++;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent++;
                                                    }
                                                    else if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) < 6)
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "X/A";
                                                        totPre += 0.5;
                                                        c1FlexGrid1[j, monthDays + 8] = totPre;
                                                        TotalPresent += 0.5;

                                                        totabs += 0.5;
                                                        c1FlexGrid1[j, monthDays + 9] = totabs;
                                                        TotalAbsent += 0.5;
                                                    }

                                                }
                                                else if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "PM")
                                                {

                                                    c1FlexGrid1[j, i + 6] = "X/A";
                                                    totPre += 0.5;
                                                    c1FlexGrid1[j, monthDays + 8] = totPre;
                                                    TotalPresent += 0.5;

                                                    totabs += 0.5;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent += 0.5;
                                                }
                                            }
                                            else
                                            {

                                                var Results2 = from row in dtDate1.AsEnumerable()
                                                               where ((Convert.ToDateTime(row.Field<DateTime>("LeaveDate")).Day == Convert.ToInt16(c1FlexGrid1[1, i + 6])))
                                                               select row;
                                                DataTable Found2 = new DataTable();
                                                if (Results2.Any())
                                                {
                                                    Found2 = Results2.CopyToDataTable();
                                                }
                                                if (Found2.Rows.Count > 0)
                                                {
                                                    if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "WO";
                                                    }
                                                    else if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO")
                                                    {
                                                        c1FlexGrid1[j, i + 6] = "HO";
                                                    }

                                                    //if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) != "WO") && (Convert.ToString(Found2.Rows[0]["AttStatus"]) != "HO"))
                                                    //{
                                                    //    totabs++;
                                                    //    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    //    TotalAbsent++;
                                                    //}
                                                    if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO") || (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO"))
                                                    {
                                                        totholi++;
                                                        c1FlexGrid1[j, monthDays + 10] = totholi;
                                                    }
                                                    //if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "SL"))
                                                    //{
                                                    //    totPaid++;
                                                    //    c1FlexGrid1[j, monthDays + 11] = totPaid;
                                                    //}

                                                }
                                                else
                                                {
                                                    c1FlexGrid1[j, i + 6] = "A";

                                                    bool cnd = true;
                                                    int befCnt1 = befCnt;
                                                    while (befCnt1 <= i)
                                                    {
                                                        if (c1FlexGrid1[j, befCnt + 1 + 6] == "X" || c1FlexGrid1[j, befCnt + 1 + 6] == "X/A")
                                                        {
                                                            cnd = false;
                                                            break;
                                                        }
                                                        befCnt1++;
                                                    }
                                                    if (cnd)
                                                    {
                                                        while (befCnt <= i)
                                                        {
                                                            c1FlexGrid1[j, befCnt + 1 + 6] = "A";
                                                            befCnt++;
                                                        }
                                                    }
                                                    befCnt = i;

                                                    totabs++;
                                                    c1FlexGrid1[j, monthDays + 9] = totabs;
                                                    TotalAbsent++;
                                                }
                                            }
                                        }
                                        c1FlexGrid1[j, monthDays + 7] = Count;

                                    }



                                }
                                else
                                {
                                    MessageBox.Show("Please select month", SW.strCompanyName);
                                    return;
                                }
                            }
                            else if (RbtnDateWise.Checked == true)
                            {

                            }
                        }
                    }

                    this.Cursor = Cursors.Default;
                }
                else
                {
                    MessageBox.Show("Please Select the Type");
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

        public void PunchReport()
        {
               double TotalAbsent = 0, TotalPresent = 0, totPre = 0, totabs = 0, totholi = 0, totPaid = 0;
               String Count = "";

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

               Cmpemptype.SelectedIndex = 0;
            #region Contracter - DateWise
           // if (TxtFrom.Text != "" && TxtTo.Text != "")
            {
                c1FlexGrid1.Cols.Frozen = 3;
                c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                c1FlexGrid1.Rows.Count = 2;
                c1FlexGrid1.Rows.Fixed = 2;
                c1FlexGrid1.Cols.Count = 14;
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
                c1FlexGrid1.Cols[8].AllowMerging = true;
                c1FlexGrid1.Cols[9].AllowMerging = true;

                c1FlexGrid1[0, 0] = "SL.No.";
                c1FlexGrid1[1, 0] = "SL.No.";

                c1FlexGrid1[0, 1] = "Employee Type ";
                c1FlexGrid1[1, 1] = "Employee Type ";

                c1FlexGrid1[0, 2] = "Employee Code";
                c1FlexGrid1[1, 2] = "Employee Code";

                c1FlexGrid1[0, 3] = "Employee Name";
                c1FlexGrid1[0, 3] = "Employee Name";


                c1FlexGrid1[0, 4] = "Department Name";
                c1FlexGrid1[1, 4] = "Department Name";

                c1FlexGrid1[0, 5] = "Designation";
                c1FlexGrid1[1, 5] = "Designation";

                c1FlexGrid1[0, 6] = "Working Location";
                c1FlexGrid1[1, 6] = "Working Location";


                c1FlexGrid1[0, 7] = "Date Of Join";
                c1FlexGrid1[1, 7] = "Date Of Join";

                TxtPresent.Visible = true;
                TxtAbsent.Visible = true;
                LblPre.Visible = true;
                lblAbs.Visible = true;
                int monthDays = 0;
                DataTable Data = new DataTable();
                DataTable Data1 = new DataTable();
                DataTable dtDate = new DataTable();
                DataTable dtDate1 = new DataTable();
                DataTable DtEmp1 = new DataTable();

                if(RbtnDateWise.Checked == true)
                {
                    if ((TxtFrom.Text != "" && TxtTo.Text != ""))
                    {
                        Data = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "ContractDayCount", "",DtAllocate1);
                        if (Data.Rows.Count > 0)
                        {
                            monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                        }
                        if (monthDays > 31)
                        {
                            MessageBox.Show("Only 31 days are allowed");
                            return;
                        }
                        Data1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "ContractDay", "", DtAllocate1);


                        DataTable Count1 = new DataTable();
                        //Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractCount", "");
                        Count1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "ContractCount", "", DtAllocate1);
                        if (Count1.Rows.Count > 0)
                        {
                            Count = Count1.Rows[0]["CountDays"].ToString();
                        }
                        dtDate = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "ContractPunchDays", "", DtAllocate1);

                        dtDate1 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "ContractPunchLeave", "", DtAllocate1);

                        if (DtAllocate1.Rows.Count > 0)
                        {
                            if (CmbEmpType.Text == "CONTRACT")
                            {
                                //DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchContract", TxtConCode.Text);
                                DtEmp1 = bl.SelectForm25New(Cmpemptype.Text, TxtFrom.Text, TxtTo.Text, "PunchContract", TxtConCode.Text, DtAllocate1);
                            }
                            else if (CmbEmpType.Text == "EMPLOYEE")
                            {
                                //DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchEmployee", "");
                                DtEmp1 = bl.SelectForm25New(Cmpemptype.Text, TxtFrom.Text, TxtTo.Text, "PunchEmployee", "", DtAllocate1);
                            }
                        }
                        else
                        {
                            MessageBox.Show("please select the Location");
                        }

                    }
                    else
                    {
                        MessageBox.Show("Please select From and To Date", SW.strCompanyName);
                        return;
                    }
                }
                else if (RbtnMonthWise.Checked == true && CmbMonth.Text != "")
                {

                    DataTable Count1 = new DataTable();

                    if (CmbEmpType.Text == "EMPLOYEE")
                    {

                        Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "DayCount", "", DtAllocate1);
                        if (Data.Rows.Count > 0)
                        {
                            monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                        }

                        Data1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Day", "", DtAllocate1);

                        Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Count", "", DtAllocate1);
                        if (Count1.Rows.Count > 0)
                        {
                            Count = Count1.Rows[0]["CountDays"].ToString();
                        }
                        dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchDays", "", DtAllocate1);

                        dtDate1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchLeave", "", DtAllocate1);
                        if (DtAllocate1.Rows.Count > 0)
                        {
                            DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchEmployee", "", DtAllocate1);
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Location");
                        }
                    }
                    else if (CmbEmpType.Text == "CONTRACT")
                    {
                       
                        Data = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractDayCount", "", DtAllocate1);
                        if (Data.Rows.Count > 0)
                        {
                            monthDays = Convert.ToInt16(Data.Rows[0]["Coun"].ToString());
                        }

                        Data1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractDay", "", DtAllocate1);
                        c1FlexGrid1.Cols.Add(monthDays);

                        Count1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractCount", "", DtAllocate1);
                        if (Count1.Rows.Count > 0)
                        {
                            Count = Count1.Rows[0]["CountDays"].ToString();
                        }
                        dtDate = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractPunchDays", "",DtAllocate1);

                        dtDate1 = bl.SelectForm25("", Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "ContractPunchLeave", "", DtAllocate1);
                        if (DtAllocate1.Rows.Count > 0)
                        {
                            DtEmp1 = bl.SelectForm25(Cmpemptype.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "PunchContract", TxtConCode.Text, DtAllocate1);
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Location");
                        }
                        
                    }

                }
                else
                {
                    MessageBox.Show("Please select Month and Year", SW.strCompanyName);
                    return;
                }
                //if (Data.Rows.Count > 1)
                //{
                //    monthDays = Convert.ToInt16(Data.Rows[0]["EmployeeCode"].ToString());
                //}
                c1FlexGrid1.Cols.Add(monthDays);
                ///Dates///
                ///
                c1FlexGrid1.Cols[monthDays + 8].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 8] = "Total Days";
                c1FlexGrid1[1, monthDays + 8] = "Total Days";

                c1FlexGrid1.Cols[monthDays + 9].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 9] = "No.of days Present";
                c1FlexGrid1[1, monthDays + 9] = "No.of days Present";

                c1FlexGrid1.Cols[monthDays + 10].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 10] = "No.of days Absent";
                c1FlexGrid1[1, monthDays + 10] = "No.of days Absent";

                c1FlexGrid1.Cols[monthDays + 11].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 11] = "No.of Holidays";
                c1FlexGrid1[1, monthDays + 11] = "No.of Holidays";


                c1FlexGrid1.Cols[monthDays + 13].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 13] = "Date Of Resign";
                c1FlexGrid1[1, monthDays + 13] = "Date Of Resign";

                c1FlexGrid1.Cols.Add();
                c1FlexGrid1.Cols[monthDays + 14].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 14] = "Level";
                c1FlexGrid1[1, monthDays + 14] = "Level";

                c1FlexGrid1.Cols[monthDays + 12].AllowMerging = true;
                c1FlexGrid1[0, monthDays + 12] = "Total Paid Days";
                c1FlexGrid1[1, monthDays + 12] = "Total Paid Days";

                for (int i = 0; i < Data1.Rows.Count; i++)
                {
                    c1FlexGrid1[0, i + 8] = "Dates";
                    c1FlexGrid1.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    c1FlexGrid1[1, i + 8] = Convert.ToDateTime(Data1.Rows[i]["Date"].ToString()).ToString("dd/MM/yyyy");
                    c1FlexGrid1.AutoSizeCols();
                    c1FlexGrid1.Cols[i + 8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                }
                c1FlexGrid1.Rows.Count = 2;


                if (MdlAuto.UserProfileActivated == 1)
                {
                    var Results = from row in DtEmp1.AsEnumerable()
                                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    DtEmp1 = Found;
                }
                if (DtEmp1.Rows.Count > 0)
                {
                    for (int i = 0; i < DtEmp1.Rows.Count; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i + 2, 0] = (i + 1).ToString();
                        c1FlexGrid1[i + 2, 1] = DtEmp1.Rows[i]["EmployeeType"].ToString();
                        c1FlexGrid1[i + 2, 2] = DtEmp1.Rows[i]["EmployeeCode"].ToString();
                        c1FlexGrid1[i + 2, 3] = DtEmp1.Rows[i]["EmployeeName"].ToString();
                        c1FlexGrid1[i + 2, 4] = DtEmp1.Rows[i]["DepartmentName"].ToString();
                        c1FlexGrid1[i + 2, 5] = DtEmp1.Rows[i]["DesignationName"].ToString();
                        c1FlexGrid1[i + 2, 6] = DtEmp1.Rows[i]["WorkingLocation"].ToString();
                        c1FlexGrid1[i + 2, 7] = Convert.ToDateTime(DtEmp1.Rows[i]["DAteofJoin"]).ToString("dd/MM/yyyy");
                        if (Convert.ToDateTime(DtEmp1.Rows[i]["DateofResign"]).ToString("dd/MM/yyyy") == "01/01/1900")
                        {
                            c1FlexGrid1[i + 2, monthDays + 13] = "";
                        }
                        else
                        {
                            c1FlexGrid1[i + 2, monthDays + 13] = Convert.ToDateTime(DtEmp1.Rows[i]["DateofResign"]).ToString("dd/MM/yyyy");
                        }
                        c1FlexGrid1[i + 2, monthDays + 14] = DtEmp1.Rows[i]["Level"].ToString();
                    }

                }
                
                //Before & After Holiday Validation's//

                bool BftStatus = false;
                int BftRow = 0, BftCol = 0;


                double totdays = 0;
                for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
                {
                    totdays = Convert.ToDouble(Count);
                    totPre = 0;
                    totabs = 0;
                    totholi = 0;
                    totPaid = 0;
                    int befCnt = 0;
                    for (int i = 1; i <= monthDays; i++)
                    {
                        string DF = c1FlexGrid1[1, i + 7].ToString();

                        var Results1 = from row in dtDate.AsEnumerable()
                                       where ((row.Field<string>("employeecode") == Convert.ToString(c1FlexGrid1[j, 2])) && (Convert.ToDateTime(row.Field<DateTime>("CHECKTIME")).Day == Convert.ToDateTime(c1FlexGrid1[1, i + 7]).Day))
                                       select row;
                        DataTable Found1 = new DataTable();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "Present")
                            {
                                BftStatus = false;
                                //if (Convert.ToString(Found1.Rows[0]["WorkedHalfTime"]) == "Full Time")
                                //{

                                if (CmbEmpType.Text == "CONTRACT")
                                {
                                    if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= 6)
                                    {
                                        c1FlexGrid1[j, i + 7] = "X";
                                        totPre++;
                                        c1FlexGrid1[j, monthDays + 9] = totPre;
                                        TotalPresent++;
                                    }
                                    else if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) < 6)
                                    {
                                        c1FlexGrid1[j, i + 7] = "X/A";
                                        totPre += 0.5;
                                        c1FlexGrid1[j, monthDays + 9] = totPre;
                                        TotalPresent += 0.5;

                                        totabs += 0.5;
                                        c1FlexGrid1[j, monthDays + 10] = totabs;
                                        TotalAbsent += 0.5;

                                    }
                                }
                                else
                                {
                                    if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= Convert.ToDouble(Found1.Rows[0]["shiftTime"]))
                                    {
                                        c1FlexGrid1[j, i + 7] = "X";
                                        totPre++;
                                        c1FlexGrid1[j, monthDays + 9] = totPre;
                                        TotalPresent++;
                                    }
                                    else if (Convert.ToDouble(Found1.Rows[0]["BetweenTime"]) >= 6)
                                    {
                                        c1FlexGrid1[j, i + 7] = "X/A";
                                        totPre += 0.5;
                                        c1FlexGrid1[j, monthDays + 9] = totPre;
                                        TotalPresent += 0.5;

                                        totabs += 0.5;
                                        c1FlexGrid1[j, monthDays + 10] = totabs;
                                        TotalAbsent += 0.5;

                                    }
                                    else
                                    {
                                        c1FlexGrid1[j, i + 7] = "A";
                                        totabs++;
                                        TotalAbsent++;
                                    }
                                }

                            }
                            else if (Convert.ToString(Found1.Rows[0]["AttStatus"]) == "PM")
                            {

                                c1FlexGrid1[j, i + 7] = "X/A";
                                totPre += 0.5;
                                c1FlexGrid1[j, monthDays + 9] = totPre;
                                TotalPresent += 0.5;

                                totabs += 0.5;
                                c1FlexGrid1[j, monthDays + 10] = totabs;
                                TotalAbsent += 0.5;
                            }
                        }
                        else
                        {

                            var Results2 = from row in dtDate1.AsEnumerable()
                                           where ((Convert.ToDateTime(row.Field<DateTime>("LeaveDate")).Day == Convert.ToDateTime(c1FlexGrid1[1, i + 7]).Day)
                                           && (row.Field<string>("LocationName") == Convert.ToString(c1FlexGrid1[j, 6]) || row.Field<string>("LocationName") =="ALL"))
                                           select row;
                            DataTable Found2 = new DataTable();
                            if (Results2.Any())
                            {
                                Found2 = Results2.CopyToDataTable();
                            }
                            if (Found2.Rows.Count > 0)
                            {
                                int ResignFlg = 0;
                                if (string.IsNullOrEmpty(c1FlexGrid1[j, monthDays + 13].ToString()))
                                {
                                    ResignFlg = 1;
                                }
                                else
                                {
                                    if ((Convert.ToDateTime(Found2.Rows[0]["LeaveDate"]) <= Convert.ToDateTime(c1FlexGrid1[j, monthDays + 13])))
                                    {
                                        ResignFlg = 1;
                                    }
                                }
                                if ((Convert.ToDateTime(Found2.Rows[0]["LeaveDate"]) >= Convert.ToDateTime(c1FlexGrid1[j, 7])) && ResignFlg == 1)
                                {
                                    if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO")
                                    {
                                        c1FlexGrid1[j, i + 7] = "WO";
                                    }
                                    else if (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO")
                                    {
                                        c1FlexGrid1[j, i + 7] = "HO";
                                    }
                                    if ((Convert.ToString(Found2.Rows[0]["AttStatus"]) == "WO") || (Convert.ToString(Found2.Rows[0]["AttStatus"]) == "HO"))
                                    {
                                        totholi++;
                                        //For Before Holiday Attendance//

                                        if (c1FlexGrid1[j, (i - 1) + 7] == "A")
                                        {
                                            BftStatus = true;
                                            BftRow = j;
                                            BftCol = i + 7;
                                        }

                                    }
                                }
                                else
                                {
                                    c1FlexGrid1[j, i + 7] = "";
                                    totdays--;
                                }
                                //if ((Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "EL") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "CO") || (Convert.ToString(Found1.Rows[0]["AttendanceStatus"]) == "SL"))
                                //{
                                //    totPaid++;
                                //    c1FlexGrid1[j, monthDays + 11] = totPaid;
                                //}

                            }
                            else
                            {
                                int ResignFlg = 0;
                                if (string.IsNullOrEmpty(c1FlexGrid1[j, monthDays + 13].ToString()))
                                {
                                    ResignFlg = 1;
                                }
                                else
                                {
                                    if ((Convert.ToDateTime(c1FlexGrid1[1, i + 7]) <= Convert.ToDateTime(c1FlexGrid1[j, monthDays + 13])))
                                    {
                                        ResignFlg = 1;
                                    }
                                }
                                if ((Convert.ToDateTime(c1FlexGrid1[1, i + 7]) >= Convert.ToDateTime(c1FlexGrid1[j, 7])) && ResignFlg == 1)
                                {
                                    c1FlexGrid1[j, i + 7] = "A";

                                    /*bool cnd = true;
                                    int befCnt1 = befCnt;
                                    while (befCnt1 <= i)
                                    {
                                        if (c1FlexGrid1[j, befCnt + 1 + 7] == "X" || c1FlexGrid1[j, befCnt + 1 + 7] == "X/A")
                                        {
                                            cnd = false;
                                            break;
                                        }
                                        befCnt1++;
                                    }
                                    if (cnd)
                                    {
                                        while (befCnt <= i)
                                        {
                                            if ((c1FlexGrid1[j, befCnt + 1 + 7] == "WO" || c1FlexGrid1[j, befCnt + 1 + 7] == "HO") && (c1FlexGrid1[j, befCnt + 1 + 7] == "A" || c1FlexGrid1[j, befCnt + 2 + 7] == "A"))
                                            {
                                                c1FlexGrid1[j, befCnt + 1 + 7] = "A";
                                            }
                                            befCnt++;
                                        }
                                    }
                                    befCnt = i;*/

                                    if (BftStatus == true)
                                    {
                                        if (BftRow == j)
                                        {
                                            for (int L = 1; L <= (i + 7) - BftCol; L++)
                                            {
                                                if (c1FlexGrid1[j, (i + 7) - L] == "WO" || c1FlexGrid1[j, (i + 7) - L] == "HO")
                                                {
                                                    c1FlexGrid1[j, (i + 7) - L] = "A";
                                                    totabs++;
                                                    totholi--;
                                                }
                                            }
                                            BftStatus = false;
                                        }
                                        else
                                        {
                                            BftStatus = false;
                                        }
                                    }
                                    totabs++;
                                    TotalAbsent++;

                                }
                                else
                                {
                                    c1FlexGrid1[j, i + 7] = "";
                                    totdays--;
                                }
                            }
                        }
                    }
                    c1FlexGrid1[j, monthDays + 8] = totdays;
                    c1FlexGrid1[j, monthDays + 11] = totholi;
                    c1FlexGrid1[j, monthDays + 10] = totabs;
                    c1FlexGrid1[j, monthDays + 12] = totPre + totholi;

                }



            }

            #endregion
        }

        private void PunchReport_Load(object sender, EventArgs e)
        {
          
            CmbFirstType.SelectedIndex = 0;
            if (CmbFirstType.Text == "DateWise")
            {
                TxtDate.Visible = true;
                LblDate.Visible = true;
                CmbDepartment.Visible = true;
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
                LblType.Visible = true;
                TxtPresent.Visible = true;
                TxtAbsent.Visible = true;
                LblPre.Visible = true;
                lblAbs.Visible = true;
                TxtFromDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            }
            else if (CmbFirstType.Text == "EmployeeWise")
            {
                LblType.Visible = false;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                CmbDepartment.Visible = false;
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
            label4.Visible = false;
            CmbEmpType.Visible = false;
            label5.Visible = false;
            TxtConCode.Visible = false;
            TxtConName.Visible = false;

            if (CmbType.Text == "PUNCH REGISTER")
            {
                RbtnMonthWise.Checked = true;
                label6.Visible = false;
                TxtFrom.Visible = false;
                dateTimePicker2.Visible = false;
                label8.Visible = false;
                TxtTo.Visible = false;
                dateTimePicker3.Visible = false;
                TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker3);
            }
            else
            {
                RbtnMonthWise.Visible = false;
                RbtnDateWise.Visible = false;
                label6.Visible = false;
                TxtFrom.Visible = false;
                dateTimePicker2.Visible = false;
                label8.Visible = false;
                TxtTo.Visible = false;
                dateTimePicker3.Visible = false;
            }
            CmbLocation();
        }

        public void CmbLocation()
        {

            DataTable dt2 = new DataTable();
            dt2 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "Department", "", DtAllocate1);
            if (dt2.Rows.Count > 0)
            {
                ChkListLocation.Items.Clear();
                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    ChkListLocation.Items.Add(dt2.Rows[i]["LocationName"].ToString());
                }
            }
        }


        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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
            CmbType.SelectedIndex = -1;
            CmbFirstType.SelectedIndex = 0;
            CmbMonth.SelectedIndex = -1;

            this.chart1.Series.Clear();
            this.chart1.Titles.Clear();
            TxtDate.Visible = false;
            LblDate.Visible = false;
            CmbDepartment.Visible = false;
            TxtDeptName.Visible = false;
            TxtDeptCode.Visible = false;
            LblDate.Visible = false;
            LblDept.Visible = false;
            FromDtp.Visible = false;
            ToDtp.Visible = false;
            dateTimePicker1.Visible = false;
            Cmpemptype.SelectedIndex = -1;
            CmbEmpType.SelectedIndex = -1;
            TxtConCode.Clear();
            TxtConName.Clear();
            label4.Visible = false;
            CmbEmpType.Visible = false;
            label5.Visible = false;
            TxtConCode.Visible = false;
            TxtConName.Visible = false;
            ///    ///
            ///    lbl
            ///    
            LblType.Visible = false;
            TxtFromDt.Visible = false;
            TxtToDt.Visible = false;
            TxtEmployeeCode.Visible = false;
            TxtEmployeeName.Visible = false;
            LblEmpl.Visible = false;
            LblFrmDt.Visible = false;
            LblToDt.Visible = false;

            SW.SWCntrlsClear(this);
            CmbFirstType_SelectedIndexChanged(sender, e);
            CmbFirstType.Text = "Attendance Register";

            RbtnMonthWise.Checked = true;
            RbtnMonthWise.Visible = true;
            RbtnDateWise.Visible = true;
            label6.Visible = false;
            TxtFrom.Visible = false;
            dateTimePicker2.Visible = false;
            label8.Visible = false;
            TxtTo.Visible = false;
            dateTimePicker3.Visible = false;
            TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            LblMonth.Visible = true;
            CmbMonth.Visible = true;
            LblYear.Visible = true;
            TxtYear.Visible = true;
            //SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker3);
        }

        private void PunchReport_Activated(object sender, EventArgs e)
        {

        }

        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbFirstType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbFirstType.Text == "DateWise")
            {
                TxtDate.Visible = true;
                LblDate.Visible = true;
                CmbDepartment.Visible = true;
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
                Cmpemptype.Visible = false;
                ///    ///
                TxtFromDt.Visible = false;
                TxtToDt.Visible = false;
                TxtEmployeeCode.Visible = false;
                TxtEmployeeName.Visible = false;
                LblEmpl.Visible = false;
                LblFrmDt.Visible = false;
                LblToDt.Visible = false;
                dateTimePicker1.Visible = true;
                LblType.Visible = true;
                // label1.Visible = false;
                cboEmpType.Visible = false;
                TxtFromDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");


            }
            else if (CmbFirstType.Text == "EmployeeWise")
            {
                LblType.Visible = false;
                TxtDate.Visible = false;
                LblDate.Visible = false;
                CmbDepartment.Visible = false;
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
                Cmpemptype.Visible = false;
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
                cboEmpType.Visible = true;
            }

            else if (CmbFirstType.Text == "Attendance Register" || CmbFirstType.Text == "Late Coming" || CmbFirstType.Text == "Punch Missing")
            {
                LblType.Visible = false;

                TxtDate.Visible = false;
                LblDate.Visible = false;
                CmbDepartment.Visible = false;
                TxtDeptName.Visible = false;
                TxtDeptCode.Visible = false;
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
                cboEmpType.Visible = false;
                /// true///
                LblMonth.Visible = true;
                CmbMonth.Visible = true;
                LblS3.Visible = false;
                LblS4.Visible = false;
                LblYear.Visible = true;
                TxtYear.Visible = true;
                lblemptype.Visible = false;
                Cmpemptype.Visible = false;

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
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "PUNCH REGISTER")
            {
                label4.Visible = true;
                CmbEmpType.Visible = true;
                RbtnMonthWise.Visible = true;
                RbtnDateWise.Visible = true;
                RbtnMonthWise.Checked = true;
            }
            else
            {
                label4.Visible = false;
                CmbEmpType.Visible = false;
                RbtnMonthWise.Visible = false;
                RbtnDateWise.Visible = false;
            }
        }

        private void CmbEmpType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbEmpType.Text == "CONTRACT")
            {
              
                label5.Visible = true;
                TxtConCode.Visible = true;
                TxtConName.Visible = true;
            }
            else
            {
              
                label5.Visible = false;
                TxtConCode.Visible = false;
                TxtConName.Visible = false;
            }
        }

        private void TxtConName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //Callsearch("Employee");
                //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PunchReport");
                //FrmV.ShowDialog(this);
                Callsearch("Contract");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceRegister");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtConName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Contract");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceRegister");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtConName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Contract");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceRegister");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtConName_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtConName_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void RbtnMonthWise_CheckedChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "PUNCH REGISTER")
            {
                if (RbtnMonthWise.Checked == true)
                {
                    LblMonth.Visible = true;
                    CmbMonth.Visible = true;
                    LblS3.Visible = true;
                    LblYear.Visible = true;
                    TxtYear.Visible = true;
                    LblS4.Visible = true;
                    label6.Visible = false;
                    TxtFrom.Visible = false;
                    dateTimePicker2.Visible = false;
                    label8.Visible = false;
                    TxtTo.Visible = false;
                    dateTimePicker3.Visible = false;
                }
                else
                {
                    LblMonth.Visible = false;
                    CmbMonth.Visible = false;
                    LblS3.Visible = false;
                    LblYear.Visible = false;
                    TxtYear.Visible = false;
                    LblS4.Visible = false;
                    label6.Visible = true;
                    TxtFrom.Visible = true;
                    dateTimePicker2.Visible = true;
                    label8.Visible = true;
                    TxtTo.Visible = true;
                    dateTimePicker3.Visible = true;
                }
            }
        }

        private void RbtnDateWise_CheckedChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "PUNCH REGISTER")
            {
                if (RbtnDateWise.Checked == false)
                {
                    LblMonth.Visible = true;
                    CmbMonth.Visible = true;
                    LblS3.Visible = true;
                    LblYear.Visible = true;
                    TxtYear.Visible = true;
                    LblS4.Visible = true;
                    label6.Visible = false;
                    TxtFrom.Visible = false;
                    dateTimePicker2.Visible = false;
                    label8.Visible = false;
                    TxtTo.Visible = false;
                    dateTimePicker3.Visible = false;
                }
                else
                {
                    LblMonth.Visible = false;
                    CmbMonth.Visible = false;
                    LblS3.Visible = false;
                    LblYear.Visible = false;
                    TxtYear.Visible = false;
                    LblS4.Visible = false;
                    label6.Visible = true;
                    TxtFrom.Visible = true;
                    dateTimePicker2.Visible = true;
                    label8.Visible = true;
                    TxtTo.Visible = true;
                    dateTimePicker3.Visible = true;
                    TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //SW.AccyearValidation(TxtFrom, TxtTo, dateTimePicker2, dateTimePicker3);
                }
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
        }

        private void ChkListLocation_SelectedIndexChanged(object sender, EventArgs e)
        {
          
            
        }

        private void ChkLocAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkLocAll.Checked == true)
            {
                for (int i = 0; i < ChkListLocation.Items.Count; i++)
                {
                    ChkListLocation.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListLocation.Items.Count; i++)
                {
                    ChkListLocation.SetItemChecked(i, false);
                }
            }
        }


        public void FillData()
        {
            DtAllocate1.Clear();
            DataTable DtData1 = new DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("Location", typeof(string)));
            string[] miList1 = ChkListLocation.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();
            for (int i = 0; i < miList1.Length; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["Location"] = miList1[i].ToString();
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
        }

        private void TxtConName_TextChanged(object sender, EventArgs e)
        {
            
            DataTable dt2 = new DataTable();
            dt2 = bl.SelectForm25New("", TxtFrom.Text, TxtTo.Text, "DepartmentContract", TxtConCode.Text, DtAllocate1);
            if (dt2.Rows.Count > 0)
            {
                ChkListLocation.Items.Clear();
                for (int i = 0; i < dt2.Rows.Count; i++)
                {
                    ChkListLocation.Items.Add(dt2.Rows[i]["LocationName"].ToString());
                }
            }
        }


    }
}
