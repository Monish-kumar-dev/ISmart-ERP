using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Diagnostics;
//using CrystalDecisions.Shared;
//using CrystalDecisions.CrystalReports.Engine;
//using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmAttendance : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BlayerObj = new Blayer();
        DataTable DtDetail = new DataTable();
        int OTStartTimeRadius = 0, RoundOT = 0, StartTimeOT = 0, Workedhalftime = 240, PresentHours = 420, LeaveOtLunchDed = 0, OTStartTime=0;
        DataTable DtLeaveopening = new DataTable();
        DataTable DtLeaveDay = new DataTable();
        DataTable BeforeAfter = new DataTable();
        DataTable DetectionBeforeAfter = new DataTable();
        DataRow DRow = null;
        Blayer BL = new Blayer();

        String StrAction;
        int TotalPresent = 0, TotalAbsent = 0, TotalHalfDay = 0;

        public FrmAttendance()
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

        private void FrmAttendance_Load(object sender, EventArgs e)
        {
            Loader.Visible = false;
            SW.SWFormColor(this);
            SW.SWGridColor(gvAttendance);
            SW.SWRowHeaderNo(gvAttendance);
            SW.SWGridColor(gvDetials);
            SW.SWRowHeaderNo(gvDetials);
            SW.SWGridColor(GrdSAttendance);
            SW.SWRowHeaderNo(GrdSAttendance);
            SW.SetFunctionalrights("HR", "Attendance");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            //FillGrid();
            for (int i = 0; i < gvAttendance.RowCount - 1; i++)
            {
                gvAttendance.Rows[i].Cells[2].Value = "00:00:00";
                gvAttendance.Rows[i].Cells[2].Value = "00:00:00";
            }
            Workedhalftime = 240;
            BeforeAfter.Columns.Add(new DataColumn("AttendanceDate", typeof(string)));
            BeforeAfter.Columns.Add(new DataColumn("DedutionDate", typeof(string)));
            BeforeAfter.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            BeforeAfter.Columns.Add(new DataColumn("AttendanceStatus", typeof(string)));
            BeforeAfter.Columns.Add(new DataColumn("ConditionalStatus", typeof(string)));
            BeforeAfter.Columns.Add(new DataColumn("ModifiedStatus", typeof(string)));

            DetectionBeforeAfter.Columns.Add(new DataColumn("AttendanceDate", typeof(string)));
            DetectionBeforeAfter.Columns.Add(new DataColumn("DedutionDate", typeof(string)));
            DetectionBeforeAfter.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DetectionBeforeAfter.Columns.Add(new DataColumn("AttendanceStatus", typeof(string)));
            DetectionBeforeAfter.Columns.Add(new DataColumn("ConditionalStatus", typeof(string)));
            DetectionBeforeAfter.Columns.Add(new DataColumn("ModifiedStatus", typeof(string)));

            AttendanceStatus();
            //TxtLocationCode.Focus();
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where b.LocationCode=a.WorkingLocation", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       // SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_EmployeeMaster a,Tbl_LocationMaster b where b.LocationCode=a.LocationCode", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                      
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Total()
        {
            try
            {

                for (int i = 0; i < gvAttendance.RowCount - 1; i++)
                {
                    DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[2].Value.ToString().Substring(0,8));
                    DateTime dtTo = Convert.ToDateTime(gvAttendance.Rows[i].Cells[3].Value.ToString().Substring(0,8));
                    TimeSpan duration = (dtTo).Subtract(dtFrom);
                    (gvAttendance.Rows[i].Cells[4].Value) = duration.ToString();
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

        private void AttendanceStatus()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectAttendance("", "LeaveSetting", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    Column4.Items.Add(dt.Rows[i]["ShortName"].ToString());
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
               
                    TxtDate.Text = Convert.ToDateTime(dpkAttendanceDate.Text).ToString("dd/MM/yyyy");
                    //dpkAttendanceDate_Validated(sender, e);

          
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 7)
                  
                {
                    GrpRotation.Visible = false;
                    string EmployeeCode = (string)gvAttendance.Rows[e.RowIndex].Cells[0].Value;
                    GrpDetails.Visible = true;
                    GrpDetails.BringToFront();
                    label5.Text = EmployeeCode;
                    label2.Text = (string)gvAttendance.Rows[e.RowIndex].Cells[1].Value;
                    DataView dv = DtDetail.AsDataView();
                    dv.RowFilter = "EmployeeCode='" + EmployeeCode + "'";

                    // gvDetials.DataSource = dv;
                    gvDetials.Rows.Clear();

                    DataTable dt = new DataTable();
                    dt = dv.ToTable();

                    int j = 0;

                    for (int i = 0; i <= dv.Count - 1; i++)
                    {
                        if (dt.Rows[i]["InTime"].ToString() != "")
                        {
                            gvDetials.Rows.Add();

                            gvDetials.Rows[j].Cells[0].Value = dt.Rows[i]["intime"].ToString();
                            gvDetials.Rows[j].Cells[1].Value = dt.Rows[i]["outtime"].ToString();
                            gvDetials.Rows[j].Cells[2].Value = dt.Rows[i]["duration"].ToString();
                            j = j + 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            try
            {
                GrpDetails.Visible = false;
                if (MdlAuto.Attendancerefresh == 1)
                {
                    MdlAuto.Attendancerefresh = 0;
                    AttendatesListEmployee(label5.Text,"general");
                    AttendatesListEmployee(label5.Text, "Night");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AttendatesListEmployee(string Employeecode,string Type)
        {
            DataTable DTCount = new DataTable();
            DataTable Found = new DataTable();
            DataTable LateCount = new DataTable();
            DataTable Leave = new DataTable();
            Leave = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
            DataTable WEEKOFF = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
            DataTable PermissionHours = BL.SelectAttendance(TxtDate.Text, "ViwPermissionHours", "", "");
            TotalPresent = 0; TotalAbsent = 0; TotalHalfDay = 0;
            // DataSet ds = new DataSet();
            DataSet ds1 = new DataSet();
            String Location = TxtLocationCode.Text;
            String datejoin = Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd");
            if (Type == "general")
            {
                ds1 = BlayerObj.ShowAttendanceLocationEmployee(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date", Employeecode, Type);
            }
            else
            {
                ds1 = BlayerObj.ShowAttendanceLocationEmployee(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date", Employeecode, Type);
            }
            if (ds1.Tables[1].Rows.Count > 0)
            {
                for (int i = DtDetail.Rows.Count - 1; i >= 0; i--)
                {
                    DataRow dr = DtDetail.Rows[i];
                    if (dr["EmployeeCode"] == Employeecode)
                        dr.Delete();
                }

                var result1 = DtDetail.AsEnumerable()
                            .Union(ds1.Tables[1].AsEnumerable()).CopyToDataTable();
                DtDetail = result1.AsDataView().ToTable();
            }
            //DtDetail = ds1.Tables[2];
            for (int i = 0; i <= ds1.Tables[0].Rows.Count - 1; i++)
            {
                gvAttendance.CurrentRow.Cells[0].Value = ds1.Tables[0].Rows[i]["EmployeeCode"];
                String FILO = "0";
                // FILO = SW.SWGet_Name("FirstInLastOut", "Tbl_EmployeeMaster", "EmployeeCode", ds1.Tables[0].Rows[i]["EmployeeCode"].ToString());
                gvAttendance.CurrentRow.Cells[1].Value = ds1.Tables[0].Rows[i]["EmployeeName"];
                gvAttendance.CurrentRow.Cells[15].Value = ds1.Tables[0].Rows[i]["ShiftCode"];
                gvAttendance.CurrentRow.Cells[4].Value = ds1.Tables[0].Rows[i]["WorkIngHrs"];


                var Results1 = from row in PermissionHours.AsEnumerable()
                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                               select row;
                Found.Rows.Clear();
                if (Results1.Any())
                {
                    Found = Results1.CopyToDataTable();
                }
                if (Found.Rows.Count > 0)
                {
                    gvAttendance.CurrentRow.Cells[16].Value = Found.Rows[0]["TotalHours"];
                }
                else
                {
                    gvAttendance.CurrentRow.Cells[16].Value = TimeSpan.FromMinutes(0);
                }

                //TGH = Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value);
                //TGM = Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value);
                //TGS = Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value);

                //if (TGH == "")
                //{
                //    TGH = "00";
                //}
                //if (TGM == "")
                //{
                //    TGM = "00:00";
                //}
                //if (TGS == "")
                //{
                //    TGS = "00:00:00";
                //}

                //TotalChkH = Convert.ToInt32((TGH).ToString().Substring(0, 2));
                //TotalChkM = Convert.ToInt32((TGM).ToString().Substring(3, 2));
                //TotalChkS = Convert.ToInt32((TGS).ToString().Substring(6, 2));

                //if (TotalChkS > 0)
                //{
                //    TimeSpan Chk = new TimeSpan(0, TotalChkH, TotalChkM + 1, 00, 000);
                //    gvAttendance.CurrentRow.Cells[4].Value = Chk;
                //    TotalChkM += 1;
                //}

                //TGH1 = Convert.ToString(gvAttendance.CurrentRow.Cells[16].Value.ToString().Substring(0, 2));
                //TGM1 = Convert.ToString(gvAttendance.CurrentRow.Cells[16].Value.ToString().Substring(3, 2));

                //TimeSpan New = new TimeSpan(0, TotalChkH, TotalChkM, 00, 000);
                //int TotalMiniutes = Convert.ToInt32(New.TotalMinutes);
                //New = new TimeSpan(0, Convert.ToInt16(TGH1), Convert.ToInt16(TGM1), 00, 000);
                //TotalMiniutes += Convert.ToInt32(New.TotalMinutes);
                //gvAttendance.CurrentRow.Cells[4].Value = TimeSpan.FromMinutes(TotalMiniutes);

                DataTable DT3 = new DataTable();
                DataTable DT2 = new DataTable();
                if (Convert.ToString(ds1.Tables[0].Rows[i]["Flag"]) == "A")
                {
                    DT3 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value), "", "", "", "Intime");
                    DT2 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value), "", "", "", "OutTime");
                    if ((DT3.Rows.Count > 0) && (DT2.Rows.Count > 0))
                    {
                        gvAttendance.CurrentRow.Cells[2].Value = Convert.ToDateTime(DT3.Rows[0]["CHECKTIME"]).ToString("hh:mm:ss tt");
                        gvAttendance.CurrentRow.Cells[3].Value = Convert.ToDateTime(DT2.Rows[0]["CHECKTIME"]).ToString("hh:mm:ss tt");

                        DateTime dtFrom = Convert.ToDateTime(gvAttendance.CurrentRow.Cells[2].Value);
                        DateTime dtTo = Convert.ToDateTime(gvAttendance.CurrentRow.Cells[3].Value);

                        //TimeSpan duration = (dtTo).Subtract(dtFrom);
                        //(gvAttendance.Rows[i].Cells[4].Value) = duration.ToString();
                        gvAttendance.CurrentRow.Cells[9].Value = "Present";

                    }
                    else
                    {

                        gvAttendance.CurrentRow.Cells[9].Value = "Absent";
                        gvAttendance.CurrentRow.Cells[9].Value = ds1.Tables[0].Rows[i]["AttendanceStatus"];
                        // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                        if (WEEKOFF.Rows.Count > 0)
                        {
                            gvAttendance.CurrentRow.Cells[9].Value = "WO";
                        }
                        ///  DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
                        if (Leave.Rows.Count > 0)
                        {
                            gvAttendance.CurrentRow.Cells[9].Value = "HO";
                        }
                    }
                }
                else
                {
                    gvAttendance.CurrentRow.Cells[2].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["InTime"]).ToString("dd/MM/yyyy HH:mm:ss");
                    gvAttendance.CurrentRow.Cells[3].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["OutTime"]).ToString("dd/MM/yyyy HH:mm:ss");

                    //gvAttendance.CurrentRow.Cells[2].Value = ds1.Tables[0].Rows[i]["InTime"].ToString();
                    //gvAttendance.CurrentRow.Cells[3].Value = ds1.Tables[0].Rows[i]["OutTime"].ToString();

                    //DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[2].Value);
                    //DateTime dtTo = Convert.ToDateTime(gvAttendance.Rows[i].Cells[3].Value);

                    //TimeSpan duration = (dtTo).Subtract(dtFrom);
                    //(gvAttendance.Rows[i].Cells[4].Value) = duration.ToString();

                    gvAttendance.CurrentRow.Cells[9].Value = ds1.Tables[0].Rows[i]["AttendanceStatus"];

                    // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                    if (WEEKOFF.Rows.Count > 0)
                    {
                        gvAttendance.CurrentRow.Cells[9].Value = "WO";
                    }
                    //  DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
                    if (Leave.Rows.Count > 0)
                    {
                        gvAttendance.CurrentRow.Cells[9].Value = "HO";
                    }

                }

                if (FILO == "1")
                {

                }
                if (Convert.ToString(ds1.Tables[0].Rows[i]["LateCount"]) == "0")
                {
                    gvAttendance.CurrentRow.Cells[5].Value = "";
                }
                else
                {
                    gvAttendance.CurrentRow.Cells[5].Value = ds1.Tables[0].Rows[i]["LateCount"];
                }
                gvAttendance.CurrentRow.Cells[6].Value = ds1.Tables[0].Rows[i]["LateMin"];
                if (Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00" || Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "")
                {
                    gvAttendance.CurrentRow.Cells[11].Value = "";
                }
                else
                {
                    gvAttendance.CurrentRow.Cells[11].Value = ds1.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                }

                if ((ds1.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["WorkingHrs"].ToString() == ""))
                {
                    gvAttendance.CurrentRow.Cells[8].Value = "User";

                }
                else
                {
                    gvAttendance.CurrentRow.Cells[8].Value = "System";
                }
                //manual Attendance entry
                if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "1st Half")
                {
                    gvAttendance.CurrentRow.Cells[10].Value = "FN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "2nd Half")
                {
                    gvAttendance.CurrentRow.Cells[10].Value = "AN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "Full Time")
                {
                    gvAttendance.CurrentRow.Cells[10].Value = "Full Time";
                }
                else
                {
                    gvAttendance.CurrentRow.Cells[10].Value = ds1.Tables[0].Rows[i]["WorkedHalfTime"];
                }
                //gvAttendance.Rows[i].Cells[10].Value = ds1.Tables[0].Rows[i]["WorkedHalfTime"];
                gvAttendance.CurrentRow.Cells[13].Value = ds1.Tables[0].Rows[i]["Lessthen8HrsTime"];
                //if (gvAttendance.Rows[i].Cells[10].Value == "Full Time")
                //{
                //    DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[4].Value.ToString().Substring(0, 8));
                //    DateTime dtTo =Convert.ToDateTime("08:00:00");
                //    TimeSpan duration = (dtTo).Subtract(dtFrom);
                //    gvAttendance.Rows[i].Cells[13].Value = duration.ToString();
                //}
                //else
                //{
                //    gvAttendance.Rows[i].Cells[13].Value ="0";
                //}
                if (Convert.ToString(gvAttendance.Rows[i].Cells[9].Value) == "Present")
                {
                    gvAttendance.CurrentRow.Cells[9].Style.BackColor = Color.LightGreen;
                    gvAttendance.CurrentRow.Cells[9].Style.SelectionBackColor = Color.LightGreen;
                    if (Convert.ToString(gvAttendance.CurrentRow.Cells[10].Value) == "Full Time")
                    {
                        TotalPresent++;
                    }
                    else
                    {
                        TotalHalfDay++;
                    }
                }
                else
                {
                    TotalAbsent++;
                    gvAttendance.CurrentRow.Cells[9].Style.BackColor = Color.White;
                    gvAttendance.CurrentRow.Cells[9].Style.SelectionBackColor = Color.White;
                }
                if (Convert.ToString(gvAttendance.CurrentRow.Cells[11].Value) != "")
                {
                    gvAttendance.CurrentRow.DefaultCellStyle.BackColor = Color.White;
                    gvAttendance.CurrentRow.DefaultCellStyle.SelectionBackColor = Color.White;
                }
                DateTime dt;
                dt = Convert.ToDateTime(TxtDate.Text);
                int d = (int)dt.DayOfWeek;
                if (d == 0 && Leave.Rows.Count != 0)
                {
                    gvAttendance.CurrentRow.Cells[9].Value = "WO";
                }

                //DataTable dt1 = new DataTable();
                //dt1 = BlayerObj.SelectAttendance(TxtDate.Text, "Attendances", "", TxtLocationCode.Text);

                ////string empcode = SW.SWGet_NameTwo("EmployeeCode", "tbl_LeaveReqDateApproval", "Date",Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy"), "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value));
                //DataTable dtemp = new DataTable();
                //dtemp = BL.SelectAttendance1(TxtDate.Text, Convert.ToString(gvAttendance.Rows[i].Cells[0].Value), "", "", "", "EmpCode");
                //if (dtemp.Rows.Count > 0)
                //{
                //    string empcode = dtemp.Rows[0]["EmployeeCode"].ToString();
                //    if (empcode == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value))
                //    {
                //        for (int K = 0; K < dt1.Rows.Count; K++)
                //        {
                //            if (Convert.ToString(gvAttendance.Rows[i].Cells[0].Value) == Convert.ToString(dt1.Rows[K]["EmployeeCode"]))
                //            {
                //                //if (dt1.Rows.Count > 0)
                //                //{
                //                // gvAttendance.Rows.Add();
                //                gvAttendance.Rows[i].Cells[0].Value = dt1.Rows[K]["EmployeeCode"].ToString();
                //                gvAttendance.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value));
                //                gvAttendance.Rows[i].Cells[2].Value = "";
                //                gvAttendance.Rows[i].Cells[3].Value = "";
                //                gvAttendance.Rows[i].Cells[4].Value = "";
                //                gvAttendance.Rows[i].Cells[5].Value = "";
                //                gvAttendance.Rows[i].Cells[6].Value = "";

                //                gvAttendance.Rows[i].Cells[10].Value = dt1.Rows[K]["WorkedTime"].ToString();
                //                gvAttendance.Rows[i].Cells[11].Value = "";
                //                gvAttendance.Rows[i].Cells[13].Value = "";

                //                string ifhalf = Convert.ToString(dt1.Rows[K]["Ifhalfday"]);
                //                if (ifhalf == "")
                //                {
                //                    gvAttendance.Rows[i].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    gvAttendance.Rows[i].Cells[12].Value = "";
                //                }
                //                else
                //                {
                //                    gvAttendance.Rows[i].Cells[12].Value = dt1.Rows[K]["Ifhalfday"].ToString();
                //                    if (Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "SL" || Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "CL" || Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "EL")
                //                    {
                //                        gvAttendance.Rows[i].Cells[9].Value = "Present";
                //                    }
                //                    else
                //                    {
                //                        gvAttendance.Rows[i].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    }
                //                }
                //                // }
                //            }
                //        }
                //    }
                //}
            }

            decimal LatePeriod = 0;
            DTCount = BL.SelectRuleEngine("SelectCount", "");
            if (DTCount.Rows.Count > 0)
            {
                LatePeriod = Convert.ToDecimal(DTCount.Rows[0]["LatePeriod"]);
            }
            DataTable DTCount1 = new DataTable();
            DataTable DTCount2 = new DataTable();
            DTCount = BL.SelectAttendance(TxtDate.Text, "SelectEmployee", "", "");
            LateCount = BL.SelectAttendance(TxtDate.Text, "SelectLateCount", "", "");

            //for (int count = 0; count < gvAttendance.Rows.Count - 1; count++)
            ////{
                if (DTCount.Rows.Count > 0)
                {
                    var Results1 = from row in DTCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                                   select row;
                    var Results2 = from row in LateCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                                   select row;
                    if (Results1.Any())
                    {
                        DTCount1 = Results1.CopyToDataTable();
                    }
                    if (DTCount1.Rows.Count > 0)
                    {
                        int DHours, Dminute, GHours, Gminute = 0;
                        int Minutes = 0;
                        string GH, GM;
                        DateTime original, updated;

                        GH = Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value);
                        GM = Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value);
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }

                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Minute);
                        GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                        if (GHours >= 0)
                        {
                            if (GM.ToString().Contains("-"))
                            {
                                GM = "00:00:00";
                            }
                            Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                        }
                        else
                        {
                            GHours = Convert.ToInt32((GH).ToString().Substring(1, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(4, 2));
                        }

                        /*************Half time claculation********/
                        TimeSpan interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                        Minutes = Convert.ToInt32(interval.TotalMinutes);
                        if (Minutes >= PresentHours)
                        {
                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) == "WO" || Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) == "HO")
                            {
                                if (Minutes != 0)
                                {
                                    gvAttendance.CurrentRow.Cells[9].Value = "Present";
                                }
                            }
                            else
                            {
                                gvAttendance.CurrentRow.Cells[9].Value = "Present";
                            }
                        }
                        else
                        {
                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) != "HO")
                            {
                                gvAttendance.CurrentRow.Cells[9].Value = "Absent";
                            }
                        }

                        if (Minutes >= Workedhalftime)
                        {
                            gvAttendance.CurrentRow.Cells[10].Value = "Full Time";
                        }
                        else
                        {
                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) == "Present")
                            {
                                gvAttendance.CurrentRow.Cells[10].Value = "Half Time";

                                if (Convert.ToString(gvAttendance.CurrentRow.Cells[10].Value) == "Half Time")
                                {
                                    gvAttendance.CurrentRow.Cells[12].Value = "Absent";
                                }

                            }
                            else
                            {
                                gvAttendance.CurrentRow.Cells[10].Value = "Full Time";
                            }
                        }

                        //original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        //updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        //Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        //if (Minutes < 0)
                        //{
                        //    if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "Present")
                        //    {
                        //        gvAttendance.Rows[count].Cells[10].Value = "Half Time";
                        //    }
                        //}
                        /*************End Half time claculation********/
                        // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                        DataTable DT1 = Leave;// BL.SelectAttendance(TxtDate.Text, "Leave", "", "");

                        if (DT1.Rows.Count > 0)
                        {
                            interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            Minutes = Convert.ToInt32(interval.TotalMinutes);
                        }
                        else
                        {
                            interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            original = new DateTime(2015, 4, 1, 0, 0, 0);
                            original = original.Add(interval);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        }

                        //subtract lunch hours
                        if (Leave.Rows.Count > 0)
                        {
                            if (LeaveOtLunchDed == 1)
                            {
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                                Minutes -= (DHours * 60) + Dminute;
                            }
                        }
                        else
                        {
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                            Minutes -= (DHours * 60) + Dminute;
                            if (OTStartTimeRadius > 0)
                            {
                                int Minutes1 = 0;
                                GH = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                                GM = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                                if (GH == "")
                                {
                                    GH = "00";
                                }
                                if (GM == "")
                                {
                                    GM = "00:00";
                                }
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                                Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);

                                if (OTStartTime > 0)
                                {
                                    DateTime OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(120);
                                    int NewOtStartMinutes = Convert.ToInt32(updated.Subtract(OtStartradius).TotalMinutes);
                                    OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(NewOtStartMinutes);
                                    NewOtStartMinutes = Convert.ToInt32(original.Subtract(OtStartradius).TotalMinutes);

                                    if (NewOtStartMinutes < 0)
                                    {
                                        Minutes1 += NewOtStartMinutes;
                                    }
                                }

                                if (Minutes1 < 0)
                                {
                                    Minutes1 = -Minutes1;
                                    if (Minutes1 < OTStartTimeRadius)
                                    {
                                        Minutes += -Minutes1;
                                    }
                                }
                            }
                        }
                        if (StartTimeOT == 1 && OTStartTimeRadius == 0)
                        {
                            int Minutes1 = 0;
                            GH = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                            GM = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                            if (GH == "")
                            {
                                GH = "00";
                            }
                            if (GM == "")
                            {
                                GM = "00:00";
                            }
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                            GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                            original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                            if (Minutes1 < 0)
                            {
                                Minutes += Minutes1;
                            }
                        }

                        if (Minutes > 0)
                        {
                            if (RoundOT == 1)
                            {
                                TimeSpan ts = TimeSpan.FromMinutes(Minutes);
                                int min = 0;
                                var hours = (int)ts.TotalHours;
                                min = ts.Minutes;
                                //if (min > 0 && min <= 15)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                //else if (min > 15 && min <= 45)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 30, 00);
                                //}
                                //else if (min > 45 && min <= 59)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours + 1, 00, 00);
                                //}
                                //else
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                if (min > 0 && min <= 29)
                                {
                                    gvAttendance.CurrentRow.Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                                else if (min >= 30 && min <= 59)
                                {
                                    gvAttendance.CurrentRow.Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 30) + ":00";
                                }
                                else
                                {
                                    gvAttendance.CurrentRow.Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                            }
                            else
                            {
                                TimeSpan result = TimeSpan.FromMinutes(Minutes);
                                var hours = (int)result.TotalHours;
                                var minutes = result.Minutes;
                                gvAttendance.CurrentRow.Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", minutes) + ":00";
                            }
                        }
                        else
                        {
                            gvAttendance.CurrentRow.Cells[14].Value = "00:00:00";
                        }

                        /******************   OT Hours End   ****************/
                        GH = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                        GM = Convert.ToString(gvAttendance.CurrentRow.Cells[2].Value);
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }
                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                        GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                        Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                        original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        // DateTime updated = original.Add(new TimeSpan(-DHours, -Dminute, 0));
                        //if (Convert.ToString(gvAttendance.Rows[count].Cells[2].Value) != "" && GH != "00:00:00")
                        //{
                        //    Minutes = (Convert.ToInt32(Convert.ToDateTime(updated).Hour) * 60) + Convert.ToInt32(Convert.ToDateTime(updated).Minute);
                        //}

                        if (Minutes >= LatePeriod)
                        {
                            gvAttendance.CurrentRow.Cells[6].Value = Minutes;
                        }
                        else
                        {
                            gvAttendance.CurrentRow.Cells[6].Value = 0;
                        }
                    }
                    else
                    {
                        gvAttendance.CurrentRow.Cells[6].Value = 0;
                    }

                    if (Results2.Any())
                    {
                        DTCount2 = Results2.CopyToDataTable();
                    }

                    if (DTCount2.Rows.Count > 0)
                    {
                        if (Convert.ToDouble(gvAttendance.CurrentRow.Cells[6].Value) > 0)
                        {
                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[12].Value) == "" && Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value) != "00:00:00")
                            {
                                gvAttendance.CurrentRow.Cells[5].Value = 1 + Convert.ToInt32(DTCount2.Rows[0]["latecount"]);
                            }
                            else
                            {
                                gvAttendance.CurrentRow.Cells[6].Value = 0;
                                gvAttendance.CurrentRow.Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.CurrentRow.Cells[5].Value = 0;
                        }
                    }
                    else
                    {
                        if (Convert.ToDouble(gvAttendance.CurrentRow.Cells[6].Value) > 0)
                        {
                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[12].Value) == "" && Convert.ToString(gvAttendance.CurrentRow.Cells[4].Value) != "00:00:00")
                            {
                                gvAttendance.CurrentRow.Cells[5].Value = 1;
                            }
                            else
                            {
                                gvAttendance.CurrentRow.Cells[6].Value = 0;
                                gvAttendance.CurrentRow.Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.CurrentRow.Cells[5].Value = 0;
                        }
                    }

                  
                    DTCount1.Rows.Clear();
                }
            //}
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(gvAttendance))
                    {
                        DialogResult result;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            result = MessageBox.Show("Do you want to Save the details?", "Attendance", MessageBoxButtons.YesNo);
                        }
                        else
                        {
                            result = MessageBox.Show("Do you want to Update the details?", "Attendance", MessageBoxButtons.YesNo);
                        }
                        if (result == DialogResult.Yes)
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {

                                if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                                {
                                    TxtDate.Text = "";
                                    MessageBox.Show("Already Attendance processed", SW.strCompanyName);
                                    TxtDate.Focus();
                                    return;
                                }

                            }

                            DataSet ds = new DataSet();
                            ds.Tables.Add();
                            ds.Tables[0].Columns.Add("EmployeeCode");
                            ds.Tables[0].Columns.Add("EmployeeName");
                            ds.Tables[0].Columns.Add("InTime");
                            ds.Tables[0].Columns.Add("OutTime");
                            ds.Tables[0].Columns.Add("WorkingHrs");
                            ds.Tables[0].Columns.Add("LateCount");
                            ds.Tables[0].Columns.Add("LateMinute");
                            ds.Tables[0].Columns.Add("UserId");
                            ds.Tables[0].Columns.Add("AttendanceStatus");
                            ds.Tables[0].Columns.Add("WorkedHalfTime");
                            ds.Tables[0].Columns.Add("LessThen8HrsWorked");
                            ds.Tables[0].Columns.Add("LessThen8HrsTime");
                            ds.Tables[0].Columns.Add("IfHalfDay");
                            ds.Tables[0].Columns.Add("OTHours");
                            ds.Tables[0].Columns.Add("ShiftCode");

                            for (int i = 0; i <= gvAttendance.Rows.Count - 1; i++)
                            {
                                DataRow dr = ds.Tables[0].NewRow();

                                ds.Tables[0].Rows.Add(dr);
                                ds.Tables[0].Rows[i]["EmployeeCode"] = gvAttendance.Rows[i].Cells[0].Value;
                                ds.Tables[0].Rows[i]["EmployeeName"] = gvAttendance.Rows[i].Cells[1].Value;
                                ds.Tables[0].Rows[i]["InTime"] = gvAttendance.Rows[i].Cells[2].Value;
                                ds.Tables[0].Rows[i]["OutTime"] = gvAttendance.Rows[i].Cells[3].Value;
                                ds.Tables[0].Rows[i]["WorkingHrs"] = gvAttendance.Rows[i].Cells[4].Value;
                                if (Convert.ToString(gvAttendance.Rows[i].Cells[5].Value) == "")
                                {
                                    ds.Tables[0].Rows[i]["LateCount"] = "0";
                                }
                                else
                                {
                                    ds.Tables[0].Rows[i]["LateCount"] = gvAttendance.Rows[i].Cells[5].Value;
                                }
                                ds.Tables[0].Rows[i]["LateMinute"] = gvAttendance.Rows[i].Cells[6].Value;
                                ds.Tables[0].Rows[i]["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                                ds.Tables[0].Rows[i]["AttendanceStatus"] = gvAttendance.Rows[i].Cells[9].Value;
                                ds.Tables[0].Rows[i]["WorkedHalfTime"] = gvAttendance.Rows[i].Cells[10].Value;
                                ds.Tables[0].Rows[i]["LessThen8HrsWorked"] = gvAttendance.Rows[i].Cells[11].Value;
                                ds.Tables[0].Rows[i]["LessThen8HrsTime"] = gvAttendance.Rows[i].Cells[13].Value;
                                ds.Tables[0].Rows[i]["IfHalfDay"] = gvAttendance.Rows[i].Cells[12].Value;
                                ds.Tables[0].Rows[i]["OTHours"] = gvAttendance.Rows[i].Cells[14].Value;
                                ds.Tables[0].Rows[i]["ShiftCode"] = gvAttendance.Rows[i].Cells[15].Value;
                            }

                            DataTable dt = new DataTable();
                            dt = BlayerObj.AttendanceSave("Insert", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), ds, TxtLocationCode.Text, CmbEmpType.Text, BeforeAfter, DetectionBeforeAfter);
                            if (dt.Rows[0][0].ToString() == "Saved Successfully")
                            {

                                if (BtnSubmit.Text == "&Submit")
                                {
                                    MessageBox.Show("Attendance Record Saved Successfully");
                                }
                                else
                                {
                                    MessageBox.Show("Attendance Record Updated Successfully");
                                }
                                MdlAuto.Attendancerefresh = 0;
                                SW.SetFunctionalrights("HR", "Attendance");
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                TxtDate.Clear();
                                TxtTotalPresent.Clear();
                                TxtTotalAbsent.Clear();
                                TxtTotalHafDay.Clear();
                                gvAttendance.Rows.Clear();
                                gvDetials.Rows.Clear();
                                TxtLocationCode.Clear();
                                TxtLocationName.Clear();
                                CmbEmpType.Text = "Company";
                                dpkAttendanceDate.Enabled = true;
                                TxtDate.Enabled = true;
                                BtnProcess.Enabled = true;
                                BeforeAfter.Rows.Clear();
                                DetectionBeforeAfter.Rows.Clear();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }                  
                
        //ReportDocument cryRpt;
        private void ShowRpt()
        {
           
        }

    

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                 StrAction = "Cancel";
                 if (SW.SWCallSave(this, StrAction))
                 {
                     GrpDetails.Visible = false;
                     MdlAuto.Attendancerefresh = 0;
                     TxtDate.Clear();
                     TxtTotalPresent.Clear();
                     TxtTotalAbsent.Clear();
                     TxtTotalHafDay.Clear();
                     gvAttendance.Rows.Clear();
                     gvDetials.Rows.Clear();
                     TxtLocationCode.Clear();
                     TxtLocationName.Clear();
                     CmbEmpType.Text = "Company";
                     dpkAttendanceDate.Enabled = true;
                     SW.SetFunctionalrights("HR", "Attendance");
                     StrAction = "Save";
                     BtnProcess.Enabled = true;
                     TxtDate.Enabled = true;
                     SW.SWFormButtonStatus(this, "Save");
                 }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvDetials_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvDetials);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvDetials_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(gvDetials);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlDesination_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAttendance.SelectedTab.Text == "Edit")
                {
                    CmbSEmpType.Text = "Company";
                    if (CmbSEmpType.Text == "Company")
                    {
                        //FlexEditAtten.Rows.Count = 1;
                        DataTable dt = new DataTable();
                        dt = BL.SelectAttendance("", "EmployeeType2", "", "");
                       // dt = BL.SelectAttendance("", "Fill", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            FlexEditAtten.DataSource = dt;
                            SW.SWRowHeaderNocomp(FlexEditAtten);
                            //for (int i = 0; i < dt.Rows.Count; i++)
                            //{
                            //    FlexEditAtten.Rows.Add();
                            //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                            //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                            //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                            //}
                        }
                        FlexEditAtten.ClearFilter(1);
                        FlexEditAtten.ClearFilter(2);
                        FlexEditAtten.ClearFilter(3);
                       

                        //GrdSAttendance.Rows.Clear();
                        //DataTable dt = new DataTable();
                        //dt = BL.SelectAttendance("", "EmployeeType2", "","");
                        //if (dt.Rows.Count > 0)
                        //{
                        //    for (int i = 0; i < dt.Rows.Count; i++)
                        //    {
                        //        GrdSAttendance.Rows.Add();
                        //        GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                        //        GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                        //        GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");

                        //    }
                        //}
                    }
                    else
                    {
                        if (TxtSDate.Text != "")
                        {
                           // FlexEditAtten.Rows.Count = 1;
                            DataTable dt = new DataTable();
                            dt = BL.SelectAttendance(TxtSDate.Text, "TextChange", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                FlexEditAtten.DataSource = dt;
                                SW.SWRowHeaderNocomp(FlexEditAtten);
                                //for (int i = 0; i < dt.Rows.Count; i++)
                                //{
                                //    FlexEditAtten.Rows.Add();
                                //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                                //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                                //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                                //}
                            }
                            FlexEditAtten.ClearFilter(1);
                            FlexEditAtten.ClearFilter(2);
                            FlexEditAtten.ClearFilter(3);
                            

                            //dt = BL.SelectAttendance(TxtSDate.Text, "TextChange", "","");
                            //if (dt.Rows.Count > 0)
                            //{
                            //    for (int i = 0; i < dt.Rows.Count; i++)
                            //    {
                            //        GrdSAttendance.Rows.Add();
                            //        GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                            //        GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                            //        GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                            //    }
                            //}
                        }
                    }
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SearchDPT_Validated(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
               // FillGrid();
                TxtSDate.Clear();
                CmbSEmpType.Text = "";
                CmbSEmpType.Text = "Company";
                //FlexEditAtten.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectAttendance("", "EmployeeType4", "", "");
        
                if (dt.Rows.Count > 0)
                {
                    FlexEditAtten.DataSource = dt;
                    SW.SWRowHeaderNocomp(FlexEditAtten);
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    FlexEditAtten.Rows.Add();
                    //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                    //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                    //}
                }
                FlexEditAtten.ClearFilter(1);
                FlexEditAtten.ClearFilter(2);
                FlexEditAtten.ClearFilter(3);
                

                //if (CmbSEmpType.Text == "Company")
                //{
                //    GrdSAttendance.Rows.Clear();
                //    DataTable dt = new DataTable();
                //    dt = BL.SelectAttendance("", "EmployeeType2", "","");
                //    if (dt.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < dt.Rows.Count; i++)
                //        {
                //            GrdSAttendance.Rows.Add();
                //            GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                //            GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                //            GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");

                //        }
                //    }
                //}

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        private void GrdSAttendance_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSAttendance_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            TxtSDate.Clear();
            CmbSEmpType.Text = "";
            CmbSEmpType.Text = "Company";
            //FlexEditAtten.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectAttendance("", "EmployeeType2", "", "");
            if (dt.Rows.Count > 0)
            {
                FlexEditAtten.DataSource = dt;
                SW.SWRowHeaderNocomp(FlexEditAtten);
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    FlexEditAtten.Rows.Add();
                //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                //}
            }
            FlexEditAtten.ClearFilter(1);
            FlexEditAtten.ClearFilter(2);
            FlexEditAtten.ClearFilter(3);
            
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDate.Text.Length == 10)
                {
                    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                    {
                        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                        TxtDate.Clear();
                        gvAttendance.Rows.Clear();
                        return;
                    }
                    if (StrAction == "Save")
                    {

                        if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                        {
                            TxtDate.Text = "";
                            gvAttendance.Rows.Clear();
                            TxtDate.Focus();

                        }
                     
                    }
                }

            }


            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDate);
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDate.Text != "")
                {
                    if (TxtDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDate.Text);
                        TxtDate.Clear();
                        TxtDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AttendatesList()
        {
            DataTable DTCount = new DataTable();
            DataTable Found = new DataTable();
            DataTable Found1 = new DataTable();
            DataTable LateCount = new DataTable();
            DataTable Leave = new DataTable();
            DataTable Leave1 = new DataTable();
            DataTable DtAtt = new DataTable();
            DataTable Shift = new DataTable();

            DtAtt = BL.SelectAttendance("", "", "Auto Attendance", TxtLocationCode.Text);
            Leave1 = BL.SelectAttendance(TxtDate.Text, "Leave1", "", "");
            Leave = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
            DataTable WEEKOFF = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
            DataTable WO = BL.SelectAttendance(TxtDate.Text, "WO", "", "");
            DataTable PermissionHours = BL.SelectAttendance(TxtDate.Text, "ViwPermissionHours", "", "");
            DataTable LeaveApproval = BL.SelectAttendance(TxtDate.Text, "LeaveApprovalAtt", "", "");
            DataTable ODApproval = BL.SelectAttendance(TxtDate.Text, "ODApproval", "", "");

            TotalPresent = 0; TotalAbsent = 0; TotalHalfDay = 0;
            // DataSet ds = new DataSet();
            DataSet ds1 = new DataSet();
            String Location = TxtLocationCode.Text;
            String datejoin = Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd");
            if (CmbEmpType.Text == "Contractor")
            {
                ds1 = BlayerObj.ShowAttendanceLocation(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date");
            }
            else
            {
               // ds1 = BlayerObj.ShowAttendanceLocation1(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date"); 


                ds1 = BlayerObj.ShowAttendanceLocation1(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date");  

            }
            DtDetail = ds1.Tables[2];
            //ds = BlayerObj.ShowAttendanceDetails(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date");
            gvAttendance.Rows.Clear();
            for (int i = 0; i <= ds1.Tables[0].Rows.Count - 1; i++)
            {
                gvAttendance.Rows.Add();
                gvAttendance.Rows[i].Cells[0].Value = ds1.Tables[0].Rows[i]["EmployeeCode"];
                String FILO = "0";
               // FILO = SW.SWGet_Name("FirstInLastOut", "Tbl_EmployeeMaster", "EmployeeCode", ds1.Tables[0].Rows[i]["EmployeeCode"].ToString());
                gvAttendance.Rows[i].Cells[1].Value = ds1.Tables[0].Rows[i]["EmployeeName"];
                gvAttendance.Rows[i].Cells[15].Value = ds1.Tables[0].Rows[i]["ShiftCode"];
                gvAttendance.Rows[i].Cells[4].Value = ds1.Tables[0].Rows[i]["WorkIngHrs"];


                var Results1 = from row in PermissionHours.AsEnumerable()
                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value)))
                               select row;
                Found.Rows.Clear();
                    if (Results1.Any())
                    {
                        Found = Results1.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        gvAttendance.Rows[i].Cells[16].Value = Found.Rows[0]["TotalHours"];
                    }
                    else
                    {
                        gvAttendance.Rows[i].Cells[16].Value = TimeSpan.FromMinutes(0);
                    }

                //if (Convert.ToString(ds.Tables[0].Rows[i]["InTime"].ToString()) == "")
                // {

                //TGH = Convert.ToString(gvAttendance.Rows[i].Cells[4].Value);
                //TGM = Convert.ToString(gvAttendance.Rows[i].Cells[4].Value);
                //TGS = Convert.ToString(gvAttendance.Rows[i].Cells[4].Value);

                //if (TGH == "")
                //{
                //    TGH = "00";
                //}
                //if (TGM == "")
                //{
                //    TGM = "00:00";
                //}
                //if (TGS == "")
                //{
                //    TGS = "00:00:00";
                //}

                //TotalChkH = Convert.ToInt32((TGH).ToString().Substring(0, 2));
                //TotalChkM = Convert.ToInt32((TGM).ToString().Substring(3, 2));
                //TotalChkS = Convert.ToInt32((TGS).ToString().Substring(6, 2));

                //if (TotalChkS > 0)
                //{
                //    TimeSpan Chk = new TimeSpan(0, TotalChkH, TotalChkM + 1, 00, 000);
                //    gvAttendance.Rows[i].Cells[4].Value = Chk;
                //    TotalChkM += 1;
                //}

                //TGH1 = Convert.ToString(gvAttendance.Rows[i].Cells[16].Value.ToString().Substring(0,2));
                //TGM1 = Convert.ToString(gvAttendance.Rows[i].Cells[16].Value.ToString().Substring(3,2));

                //TimeSpan New = new TimeSpan(0, TotalChkH, TotalChkM, 00, 000);
                //int TotalMiniutes = Convert.ToInt32(New.TotalMinutes);
                //New = new TimeSpan(0,Convert.ToInt16(TGH1),Convert.ToInt16(TGM1), 00, 000);
                //TotalMiniutes += Convert.ToInt32(New.TotalMinutes);
                //gvAttendance.Rows[i].Cells[4].Value = TimeSpan.FromMinutes(TotalMiniutes);

                DataTable DT3 = new DataTable();
                DataTable DT2 = new DataTable();
                if (Convert.ToString(ds1.Tables[0].Rows[i]["Flag"]) == "A")
                {
                    DT3 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), Convert.ToString(gvAttendance.Rows[i].Cells[0].Value), "", "", "", "Intime");
                    DT2 = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).ToString("dd MMM yyyy"), Convert.ToString(gvAttendance.Rows[i].Cells[0].Value), "", "", "", "OutTime");
                    if ((DT3.Rows.Count > 0) && (DT2.Rows.Count > 0))
                    {
                        gvAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(DT3.Rows[0]["CHECKTIME"]).ToString("hh:mm:ss tt");
                        gvAttendance.Rows[i].Cells[3].Value = Convert.ToDateTime(DT2.Rows[0]["CHECKTIME"]).ToString("hh:mm:ss tt");

                        DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[2].Value);
                        DateTime dtTo = Convert.ToDateTime(gvAttendance.Rows[i].Cells[3].Value);

                        //TimeSpan duration = (dtTo).Subtract(dtFrom);
                        //(gvAttendance.Rows[i].Cells[4].Value) = duration.ToString();
                        gvAttendance.Rows[i].Cells[9].Value = "Present";

                    }
                    else
                    {

                        gvAttendance.Rows[i].Cells[9].Value = "Absent";
                        gvAttendance.Rows[i].Cells[9].Value = ds1.Tables[0].Rows[i]["AttendanceStatus"];
                       // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                       
                      ///  DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
                        if (Leave1.Rows.Count > 0)
                        {
                            gvAttendance.Rows[i].Cells[9].Value = "HO";
                        }
                        if (Leave.Rows.Count > 0)
                        {

                            gvAttendance.Rows[i].Cells[9].Value = "WO";
                        }
                        if (WEEKOFF.Rows.Count > 0)
                        {
                            gvAttendance.Rows[i].Cells[9].Value = "WO";
                        }
                    }
                }
                else
                {
                    gvAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["InTime"]).ToString("dd/MM/yyyy HH:mm:ss");
                    gvAttendance.Rows[i].Cells[3].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["OutTime"]).ToString("dd/MM/yyyy HH:mm:ss");

                    //DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[2].Value);
                    //DateTime dtTo = Convert.ToDateTime(gvAttendance.Rows[i].Cells[3].Value);

                    //TimeSpan duration = (dtTo).Subtract(dtFrom);
                    //(gvAttendance.Rows[i].Cells[4].Value) = duration.ToString();

                    gvAttendance.Rows[i].Cells[9].Value = ds1.Tables[0].Rows[i]["AttendanceStatus"];

                   // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                   
                  //  DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
                       if (Leave1.Rows.Count > 0)
                        {
                            gvAttendance.Rows[i].Cells[9].Value = "HO";
                        }
                       if (Leave.Rows.Count > 0)
                       {

                           //gvAttendance.Rows[i].Cells[9].Value = "WO";
                           gvAttendance.Rows[i].Cells[9].Value = "HO";
                       }
                    if (WEEKOFF.Rows.Count > 0)
                    {
                        gvAttendance.Rows[i].Cells[9].Value = "WO";
                    }

                }

                   if (FILO == "1")
                   {
                       
                   }
                if (Convert.ToString(ds1.Tables[0].Rows[i]["LateCount"]) == "0")
                {
                    gvAttendance.Rows[i].Cells[5].Value = "";
                }
                else
                {
                    gvAttendance.Rows[i].Cells[5].Value = ds1.Tables[0].Rows[i]["LateCount"];
                }
                gvAttendance.Rows[i].Cells[6].Value = ds1.Tables[0].Rows[i]["LateMin"];
                if (Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00" || Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "")
                {
                    gvAttendance.Rows[i].Cells[11].Value = "";
                }
                else
                {
                    gvAttendance.Rows[i].Cells[11].Value = ds1.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                }

                if ((ds1.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["WorkingHrs"].ToString() == ""))
                {
                    gvAttendance.Rows[i].Cells[8].Value = "User";

                }
                else
                {
                    gvAttendance.Rows[i].Cells[8].Value = "System";
                }
                //manual Attendance entry
                if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "1st Half")
                {
                    gvAttendance.Rows[i].Cells[10].Value = "FN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "2nd Half")
                {
                    gvAttendance.Rows[i].Cells[10].Value = "AN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "Full Time")
                {
                    gvAttendance.Rows[i].Cells[10].Value = "Full Time";
                }
                else
                {
                    gvAttendance.Rows[i].Cells[10].Value = ds1.Tables[0].Rows[i]["WorkedHalfTime"];
                }
                //gvAttendance.Rows[i].Cells[10].Value = ds1.Tables[0].Rows[i]["WorkedHalfTime"];
                gvAttendance.Rows[i].Cells[13].Value = ds1.Tables[0].Rows[i]["Lessthen8HrsTime"];
                //if (gvAttendance.Rows[i].Cells[10].Value == "Full Time")
                //{
                //    DateTime dtFrom = Convert.ToDateTime(gvAttendance.Rows[i].Cells[4].Value.ToString().Substring(0, 8));
                //    DateTime dtTo =Convert.ToDateTime("08:00:00");
                //    TimeSpan duration = (dtTo).Subtract(dtFrom);
                //    gvAttendance.Rows[i].Cells[13].Value = duration.ToString();
                //}
                //else
                //{
                //    gvAttendance.Rows[i].Cells[13].Value ="0";
                //}
                if (Convert.ToString(gvAttendance.Rows[i].Cells[9].Value) == "Present")
                {
                    gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.LightGreen;
                    gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.LightGreen;
                    if (Convert.ToString(gvAttendance.Rows[i].Cells[10].Value) == "Full Time")
                    {
                        TotalPresent++;
                    }
                    else
                    {
                        TotalHalfDay++;
                    }
                }
                else
                {
                    TotalAbsent++;
                    gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.White;
                    gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.White;
                }

                if (Convert.ToString(gvAttendance.Rows[i].Cells[11].Value) != "")
                {
                    gvAttendance.Rows[i].DefaultCellStyle.BackColor = Color.White;
                    gvAttendance.Rows[i].DefaultCellStyle.SelectionBackColor = Color.White;
                }
                DateTime dt;
                dt = Convert.ToDateTime(TxtDate.Text);
                int d = (int)dt.DayOfWeek;
                if (d == 0 && Leave.Rows.Count != 0)
                {
                    gvAttendance.Rows[i].Cells[9].Value = "WO";
                }

                



                //DataTable dt1 = new DataTable();
                //dt1 = BlayerObj.SelectAttendance(TxtDate.Text, "Attendances", "", TxtLocationCode.Text);

                ////string empcode = SW.SWGet_NameTwo("EmployeeCode", "tbl_LeaveReqDateApproval", "Date",Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy"), "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value));
                //DataTable dtemp = new DataTable();
                //dtemp = BL.SelectAttendance1(TxtDate.Text, Convert.ToString(gvAttendance.Rows[i].Cells[0].Value), "", "", "", "EmpCode");
                //if (dtemp.Rows.Count > 0)
                //{
                //    string empcode = dtemp.Rows[0]["EmployeeCode"].ToString();
                //    if (empcode == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value))
                //    {
                //        for (int K = 0; K < dt1.Rows.Count; K++)
                //        {
                //            if (Convert.ToString(gvAttendance.Rows[i].Cells[0].Value) == Convert.ToString(dt1.Rows[K]["EmployeeCode"]))
                //            {
                //                //if (dt1.Rows.Count > 0)
                //                //{
                //                // gvAttendance.Rows.Add();
                //                gvAttendance.Rows[i].Cells[0].Value = dt1.Rows[K]["EmployeeCode"].ToString();
                //                gvAttendance.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value));
                //                gvAttendance.Rows[i].Cells[2].Value = "";
                //                gvAttendance.Rows[i].Cells[3].Value = "";
                //                gvAttendance.Rows[i].Cells[4].Value = "";
                //                gvAttendance.Rows[i].Cells[5].Value = "";
                //                gvAttendance.Rows[i].Cells[6].Value = "";

                //                gvAttendance.Rows[i].Cells[10].Value = dt1.Rows[K]["WorkedTime"].ToString();
                //                gvAttendance.Rows[i].Cells[11].Value = "";
                //                gvAttendance.Rows[i].Cells[13].Value = "";

                //                string ifhalf = Convert.ToString(dt1.Rows[K]["Ifhalfday"]);
                //                if (ifhalf == "")
                //                {
                //                    gvAttendance.Rows[i].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    gvAttendance.Rows[i].Cells[12].Value = "";
                //                }
                //                else
                //                {
                //                    gvAttendance.Rows[i].Cells[12].Value = dt1.Rows[K]["Ifhalfday"].ToString();
                //                    if (Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "SL" || Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "CL" || Convert.ToString(gvAttendance.Rows[i].Cells[12].Value) == "EL")
                //                    {
                //                        gvAttendance.Rows[i].Cells[9].Value = "Present";
                //                    }
                //                    else
                //                    {
                //                        gvAttendance.Rows[i].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    }
                //                }
                //                // }
                //            }
                //        }
                //    }
                //}
            }

            
            decimal LatePeriod = 0;
            //DTCount = BL.SelectRuleEngine("SelectCount", "");
            //if (DTCount.Rows.Count > 0)
            //{
            //    LatePeriod = Convert.ToDecimal(DTCount.Rows[0]["LatePeriod"]);
            //}

            
      /*      DataTable DTCount1 = new DataTable();
            DataTable DTCount2 = new DataTable();
            DTCount = BL.SelectAttendance(TxtDate.Text, "SelectEmployee", "", "");
            LateCount = BL.SelectAttendance(TxtDate.Text, "SelectLateCount", "", "");

            for (int count = 0; count < gvAttendance.Rows.Count - 1; count++)
            {
                if (DTCount.Rows.Count > 0)
                {
                    var Results1 = from row in DTCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                   select row;
                    var Results2 = from row in LateCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                   select row;
                    if (Results1.Any())
                    {
                        DTCount1 = Results1.CopyToDataTable();
                    }
                    if (DTCount1.Rows.Count > 0)
                    {
                        int DHours, Dminute, GHours, Gminute = 0;
                        int Minutes = 0;
                        string GH, GM;
                        DateTime original, updated;

                        GH = Convert.ToString(gvAttendance.Rows[count].Cells[4].Value);
                        GM = Convert.ToString(gvAttendance.Rows[count].Cells[4].Value);
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }

                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Minute);
                        GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                        if (GHours >= 0)
                        {
                            if (GM.ToString().Contains("-"))
                            {
                                GM = "00:00:00";
                            }
                            Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                        }
                        else
                        {
                            GHours = Convert.ToInt32((GH).ToString().Substring(1, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(4, 2));
                        }

                        /*************Half time claculation********
                        TimeSpan interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                        Minutes = Convert.ToInt32(interval.TotalMinutes);
                        if (Minutes >= PresentHours)
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "WO" || Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "HO")
                            {
                                if (Minutes != 0)
                                {
                                    gvAttendance.Rows[count].Cells[9].Value = "Present";
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[9].Value = "Present";
                            }
                        }
                        else
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "HO")
                            {
                                gvAttendance.Rows[count].Cells[9].Value = "Absent";
                            }
                        }

                        if (Minutes >= Workedhalftime)
                        {
                            gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                        }
                        else
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "Present")
                            {
                                gvAttendance.Rows[count].Cells[10].Value = "Half Time";
                                if (Convert.ToString(gvAttendance.Rows[count].Cells[10].Value) == "Half Time")
                                {
                                    gvAttendance.Rows[count].Cells[12].Value = "Absent";
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                            }
                        }

                        //original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        //updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        //Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        //if (Minutes < 0)
                        //{
                        //    if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "Present")
                        //    {
                        //        gvAttendance.Rows[count].Cells[10].Value = "Half Time";
                        //    }
                        //}
                        /*************End Half time claculation********
                        // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                        DataTable DT1 = Leave;// BL.SelectAttendance(TxtDate.Text, "Leave", "", "");

                        if (DT1.Rows.Count > 0)
                        {
                            interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            Minutes = Convert.ToInt32(interval.TotalMinutes);
                        }
                        else
                        {
                            interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            original = new DateTime(2015, 4, 1, 0, 0, 0);
                            original = original.Add(interval);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        }

                        //subtract lunch hours
                        if (Leave.Rows.Count > 0)
                        {
                            if (LeaveOtLunchDed == 1)
                            {
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                                Minutes -= (DHours * 60) + Dminute;
                            }
                        }
                        else
                        {
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                            Minutes -= (DHours * 60) + Dminute;
                            if (OTStartTimeRadius > 0)
                            {
                                int Minutes1 = 0;
                                GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                if (GH == "")
                                {
                                    GH = "00";
                                }
                                if (GM == "")
                                {
                                    GM = "00:00";
                                }
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                //GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                                //Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                                GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);

                                Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);

                                if (OTStartTime > 0)
                                {
                                    DateTime OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(120);
                                    int NewOtStartMinutes = Convert.ToInt32(updated.Subtract(OtStartradius).TotalMinutes);
                                    OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(NewOtStartMinutes);
                                    NewOtStartMinutes = Convert.ToInt32(original.Subtract(OtStartradius).TotalMinutes);

                                    if (NewOtStartMinutes < 0)
                                    {
                                        Minutes1 += NewOtStartMinutes;
                                    }
                                }
                                if (Minutes1 < 0)
                                {
                                    Minutes1 = -Minutes1;
                                    if (Minutes1 < OTStartTimeRadius)
                                    {
                                        Minutes += -Minutes1;
                                    }
                                }
                            }
                        }
                        if (StartTimeOT == 1 && OTStartTimeRadius == 0)
                        {
                            int Minutes1 = 0;
                            GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                            GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                            if (GH == "")
                            {
                                GH = "00";
                            }
                            if (GM == "")
                            {
                                GM = "00:00";
                            }
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                            //GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                            //Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));

                            GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));

                            original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                            if (Minutes1 < 0)
                            {
                                Minutes += Minutes1;
                            }
                        }

                        if (Minutes > 0)
                        {
                            if (RoundOT == 1)
                            {
                                TimeSpan ts = TimeSpan.FromMinutes(Minutes);
                                int min = 0;
                                var hours = (int)ts.TotalHours;
                                min = ts.Minutes;
                                //if (min > 0 && min <= 15)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                //else if (min > 15 && min <= 45)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 30, 00);
                                //}
                                //else if (min > 45 && min <= 59)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours + 1, 00, 00);
                                //}
                                //else
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                if (min > 0 && min <= 29)
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                                else if (min >= 30 && min <= 59)
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 30) + ":00";
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                            }
                            else
                            {
                                // gvAttendance.Rows[count].Cells[14].Value = TimeSpan.FromMinutes(Minutes);
                                // string Newmin = (Minutes / 3600) + ":" + (Minutes / 60) % 60 + ":" + (Minutes % 60);
                                TimeSpan result = TimeSpan.FromMinutes(Minutes);
                                var hours = (int)result.TotalHours;
                                var minutes = result.Minutes;
                                gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", minutes) + ":00";
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[14].Value = "00:00:00";
                        }

                        /******************   OT Hours End   ****************
                        GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                        GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }
                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                        //GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                        //Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));

                        GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                        Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));

                        original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        // DateTime updated = original.Add(new TimeSpan(-DHours, -Dminute, 0));
                        //if (Convert.ToString(gvAttendance.Rows[count].Cells[2].Value) != "" && GH != "00:00:00")
                        //{
                        //    Minutes = (Convert.ToInt32(Convert.ToDateTime(updated).Hour) * 60) + Convert.ToInt32(Convert.ToDateTime(updated).Minute);
                        //}

                        if (Minutes >= LatePeriod)
                        {
                            gvAttendance.Rows[count].Cells[6].Value = Minutes;
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[6].Value = 0;
                        }
                    }
                    else
                    {
                        gvAttendance.Rows[count].Cells[6].Value = 0;
                    }

                    if (Results2.Any())
                    {
                        DTCount2 = Results2.CopyToDataTable();
                    }
                    if (DTCount2.Rows.Count > 0)
                    {
                        if (Convert.ToDouble(gvAttendance.Rows[count].Cells[6].Value) > 0)
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[count].Cells[4].Value) != "00:00:00")
                            {
                                gvAttendance.Rows[count].Cells[5].Value = 1 + Convert.ToInt32(DTCount2.Rows[0]["latecount"]);
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[6].Value = 0;
                                gvAttendance.Rows[count].Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[5].Value = 0;
                        }
                    }
                    else
                    {
                        if (Convert.ToDouble(gvAttendance.Rows[count].Cells[6].Value) > 0)
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[count].Cells[4].Value) != "00:00:00")
                            {
                                gvAttendance.Rows[count].Cells[5].Value = 1;
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[6].Value = 0;
                                gvAttendance.Rows[count].Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[5].Value = 0;
                        }
                    }
                    DTCount1.Rows.Clear();
                }
            }*/
            //LatePeriod = 0; int graceTime = 0;
            //DTCount = BL.SelectRuleEngine("SelectCount", "");
            //if (DTCount.Rows.Count > 0)
            //{
            //    LatePeriod = Convert.ToDecimal(DTCount.Rows[0]["LatePeriod"]);
            //    graceTime = Convert.ToInt16(DTCount.Rows[0]["LateGracePeriod"]);
            //}

            LatePeriod = 0; int graceTime = 0;
            DTCount = BL.SelectRuleEngine("SelectCount", "");
            if (DTCount.Rows.Count > 0)
            {
                LatePeriod = Convert.ToDecimal(DTCount.Rows[0]["LatePeriod"]);
                graceTime = Convert.ToInt16(DTCount.Rows[0]["LateGracePeriod"]);
            }
            DataTable DTCount1 = new DataTable();
            DataTable DTCount2 = new DataTable();
            DTCount = BL.SelectAttendance(TxtDate.Text, "SelectEmployee", "", "");
            LateCount = BL.SelectAttendance(TxtDate.Text, "SelectLateCount", "", "");

            for (int count = 0; count < gvAttendance.Rows.Count - 1; count++)
            {
                if (DTCount.Rows.Count > 0)
                {
                    var Results1 = from row in DTCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                   select row;
                    var Results2 = from row in LateCount.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                   select row;
                    if (Results1.Any())
                    {
                        DTCount1 = Results1.CopyToDataTable();
                    }
                    if (DTCount1.Rows.Count > 0)
                    {
                        int DHours, Dminute, GHours, Gminute = 0, PerHours, Perminute = 0;
                        int Minutes = 0, MinutesIntime = 0, Minutesper = 0,MinNew=0;
                        string GH, GM, PerH = "", perM = "";
                        DateTime original, updated, originalintime, updatedOut, originalOuttime, UpdatedIn;
                        int DHoursPM, DminutePM, GHoursPM=0;
                        GH = Convert.ToString(gvAttendance.Rows[count].Cells[4].Value);
                        GM = Convert.ToString(gvAttendance.Rows[count].Cells[4].Value);
                        //if (Convert.ToString(gvAttendance.Rows[count].Cells[17].Value) == "AM")
                        //{
                        //    PerH = Convert.ToString(gvAttendance.Rows[count].Cells[16].Value);
                        //    perM = Convert.ToString(gvAttendance.Rows[count].Cells[16].Value);
                        //}
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }
                        if (PerH == "")
                        {
                            PerH = "00";
                        }
                        if (perM == "")
                        {
                            perM = "00:00";
                        }

                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Minute);
                        GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));

                        if (GHours >= 0)
                        {
                            if (GM.ToString().Contains("-"))
                            {
                                GM = "00:00:00";
                            }
                            Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                        }
                        else
                        {
                            GHours = Convert.ToInt32((GH).ToString().Substring(1, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(4, 2));
                        }
                        PerHours = Convert.ToInt32((PerH).ToString().Substring(0, 2));
                        if (PerHours >= 0)
                        {
                            if (perM.ToString().Contains("-"))
                            {
                                perM = "00:00:00";
                            }
                            Perminute = Convert.ToInt32((perM).ToString().Substring(3, 2));
                        }
                        else
                        {
                            PerHours = Convert.ToInt32((PerH).ToString().Substring(1, 2));
                            Perminute = Convert.ToInt32((perM).ToString().Substring(4, 2));
                        }

                        /*************Half time claculation********/
                        TimeSpan interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                        TimeSpan interval1 = new TimeSpan(0, PerHours, Perminute, 00, 000);
                        Minutesper = Convert.ToInt32(interval1.TotalMinutes);
                        Minutes = Convert.ToInt32(interval.TotalMinutes);
                        Minutes = Minutes + Minutesper;

                        /********* Comes Last One Hour ******/
                        //TimeSpan intervalIntime = new TimeSpan(0, Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Hour), Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Minute), 00, 000);
                        //originalintime = new DateTime(2015, 4, 1, 0, 0, 0);
                        //originalintime = originalintime.Add(intervalIntime);
                        //updatedOut = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                        //if (Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Hour) > 0 || Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Minute) > 0)
                        //{
                        //    MinutesIntime = Convert.ToInt32(updatedOut.Subtract(originalintime).TotalMinutes);
                        //}
                        //else
                        //{
                        //    MinutesIntime = 0;
                        //}

                        TimeSpan intervalIntime = new TimeSpan(0, Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Hour), Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Minute), 00, 000);
                        originalintime = new DateTime(2015, 4, 1, 0, 0, 0);
                        originalintime = originalintime.Add(intervalIntime);

                        TimeSpan intervalOuttime = new TimeSpan(0, Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Hour), Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Minute), 00, 000);


                        if (Convert.ToDateTime(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).ToString("dd/MM/yyyy")) > Convert.ToDateTime(TxtDate.Text))
                        {
                            originalOuttime = new DateTime(2015, 4, 2, 0, 0, 0);
                        }
                        else
                        {
                            originalOuttime = new DateTime(2015, 4, 1, 0, 0, 0);
                        }
                        originalOuttime = originalOuttime.Add(intervalOuttime);

                        //String shiftcode = SW.SWGet_Name("shiftcode", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value));

                        //String shiftname = SW.SWGet_Name("shiftname", "tbl_shift", "shiftcode", shiftcode);

                        TimeSpan threshold1 = TimeSpan.Parse("23:00");
                        TimeSpan originalTime1 = originalintime.TimeOfDay;

                        if (originalTime1 > threshold1)
                      
                        {
                            updatedOut = new DateTime(2015, 4, 2, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                            UpdatedIn = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute), 0);

                        }
                        else
                        {

                            updatedOut = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                            UpdatedIn = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute), 0);

                        }



                        // Modified By Thangarasu 01.06.2018   for change Attendance Status Consider When Late min is 0 then  Shift Start time or Original In time
                        if (originalOuttime < updatedOut)
                        {
                            if (Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Hour) > 0 || Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Minute) > 0)
                            {
                                if (originalintime > UpdatedIn)
                                {
                                    MinutesIntime = Convert.ToInt32(originalOuttime.Subtract(originalintime).TotalMinutes);
                                }
                                else
                                {
                                    MinutesIntime = Convert.ToInt32(originalOuttime.Subtract(UpdatedIn).TotalMinutes);
                                }
                            }
                            else
                            {
                                MinutesIntime = 0;
                            }

                        }
                        else
                        {
                            if (Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Hour) > 0 || Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[2].Value).Minute) > 0)
                            {
                                if (originalintime > UpdatedIn)
                                {
                                   // MinutesIntime = Convert.ToInt32(updatedOut.Subtract(originalintime).TotalMinutes);
                                    //new
                                    MinutesIntime = Convert.ToInt32(originalOuttime.Subtract(originalintime).TotalMinutes);
                                    MinutesIntime += graceTime;
                                }
                                else

                                   {
                                       

                                       //TimeSpan threshold = TimeSpan.Parse("23:00");
                                       //TimeSpan originalTime = originalintime.TimeOfDay;

                                       //if (originalTime > threshold)
                                       //{
                                       //    MinutesIntime = (int)(UpdatedIn - updatedOut).TotalMinutes;
                                       //}


                                       //else
                                       //{

                                           MinutesIntime = Convert.ToInt32(updatedOut.Subtract(UpdatedIn).TotalMinutes);
                                           //if (MinutesIntime < 0)
                                           //{
                                           //    MinutesIntime = Convert.ToInt32(UpdatedIn.Subtract(updatedOut).TotalMinutes);

                                           //}
                                      // }
                                   }
                            }
                            else
                            {
                                MinutesIntime = 0;
                            }
                        }
                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                       // MinutesIntime -= (DHours * 60) + Dminute;

                       //// MinNew = Convert.ToInt32(originalintime.Subtract(UpdatedIn).TotalMinutes);//Shift a 002
                       // MinNew = Convert.ToInt32(UpdatedIn.Subtract(originalintime).TotalMinutes);

                        if (originalintime > UpdatedIn)
                        {
                            MinNew = Convert.ToInt32(originalintime.Subtract(UpdatedIn).TotalMinutes);
                        }
                        else 
                        {
                            TimeSpan InTime = TimeSpan.Zero; // 00:00:00
                            if (originalintime.TimeOfDay > InTime)
                            {
                                MinNew = Convert.ToInt32(UpdatedIn.Subtract(originalintime).TotalMinutes);
                            }
                        }

                      //  if (MinNew <= MdlAuto.Lateminute)
                        if (MinNew < MdlAuto.Lateminute)
                        {
                            MinutesIntime -= (DHours * 60) + Dminute;
                        }

                        //DataTable Found121 = new DataTable();
                        //var Results121 = from row in PermissionHours.AsEnumerable()
                        //                 where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                        //               select row;
                        //Found.Rows.Clear();
                        //if (Results121.Any())
                        //{
                        //    Found121 = Results121.CopyToDataTable();
                        //}
                        //if (Found121.Rows.Count > 0)
                        //{
                        //    if ((Found121.Rows[0]["FromTime"]).ToString() == "09:00")
                        //    {
                        //        DHoursPM = Convert.ToInt32((Found121.Rows[0]["TotalHours"]).ToString().Substring(0, 2));
                        //        DminutePM = Convert.ToInt32((Found121.Rows[0]["TotalHours"]).ToString().Substring(3, 2));
                        //        GHoursPM = (DHoursPM * 60) + DminutePM;
                        //    }
                        //}
                        //else
                        //{
                        //    GHoursPM = 0;
                        //}
                        if (MinNew < 0)
                        {
                            MinNew = 0;
                        }
                       

                        if (MinNew <= MdlAuto.Lateminute)
                        {
                            MinutesIntime = MinutesIntime + MinNew;
                        }

                        //if (GHoursPM > 0)
                        //{
                        //    MinutesIntime = MinutesIntime + GHoursPM;
                        //}

                        /******* End *****/

                        if (MinutesIntime >= PresentHours)
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "WO" || Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "HO")
                            {
                                if (Minutes != 0)
                                {
                                    gvAttendance.Rows[count].Cells[9].Value = "Present";
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[9].Value = "Present";
                            }
                        }
                        else
                        {
                            //if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "HO")
                            //{
                            //    gvAttendance.Rows[count].Cells[9].Value = "Absent";
                            //}

                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) != "HO")
                            {
                                string inputDate = TxtDate.Text; 
                               DateTime dt = DateTime.ParseExact(inputDate, "dd/MM/yyyy", CultureInfo.InvariantCulture);

                                string Date = dt.ToString("yyyy-MM-dd");


                                String ODFN = SW.SWGet_NameTwo("AssignedNoonType", "ViwODRequest", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value), "LeaveDate", Date);
                                String ODAN = SW.SWGet_NameTwo("AssignedNoonTypeTo", "ViwODRequest", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value), "LeaveDate", Date);
                                if (ODFN=="FN")
                                {
                                    gvAttendance.Rows[count].Cells[9].Value = "OD";
                                }
                                else if (ODAN == "AN")
                                {
                                    gvAttendance.Rows[count].Cells[9].Value = "OD";
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[9].Value = "Absent";
                                }
                            }
                        }

                        if (MinutesIntime >= Workedhalftime)
                        {
                            gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                        }
                        else
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "Present")
                            {
                                gvAttendance.Rows[count].Cells[10].Value = "Half Time";

                                if (Convert.ToString(gvAttendance.Rows[count].Cells[10].Value) == "Half Time")
                                {
                                    gvAttendance.Rows[count].Cells[12].Value = "Absent";
                                }

                            }
                            else
                            {
                                string inputDate = TxtDate.Text;
                                DateTime dt = DateTime.ParseExact(inputDate, "dd/MM/yyyy", CultureInfo.InvariantCulture);

                                string Date = dt.ToString("yyyy-MM-dd");

                                String ODFN = SW.SWGet_NameTwo("AssignedNoonType", "ViwODRequest", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value), "LeaveDate", Date);
                                String ODAN = SW.SWGet_NameTwo("AssignedNoonTypeTo", "ViwODRequest", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value), "LeaveDate", Date);
                               
                                if (ODFN == "FN" && ODAN == "AN")
                                {
                                    gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                                }
                                else if (ODFN == "FN")
                                {
                                    gvAttendance.Rows[count].Cells[10].Value = "Half Time";

                                    if (Convert.ToString(gvAttendance.Rows[count].Cells[10].Value) == "Half Time")
                                    {
                                        gvAttendance.Rows[count].Cells[12].Value = "Absent";
                                    }
                                }
                                else if (ODAN == "AN")
                                {
                                    gvAttendance.Rows[count].Cells[10].Value = "Half Time";

                                    if (Convert.ToString(gvAttendance.Rows[count].Cells[10].Value) == "Half Time")
                                    {
                                        gvAttendance.Rows[count].Cells[12].Value = "Absent";
                                    }
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                                }
                                
                            }
                        }

                        //original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        //updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        //Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        //if (Minutes < 0)
                        //{
                        //    if (Convert.ToString(gvAttendance.Rows[count].Cells[9].Value) == "Present")
                        //    {
                        //        gvAttendance.Rows[count].Cells[10].Value = "Half Time";
                        //    }
                        //}
                        /*************End Half time claculation********/
                        // DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                        DataTable DT1 = Leave;// BL.SelectAttendance(TxtDate.Text, "Leave", "", "");

                        if (DT1.Rows.Count > 0)
                        {
                            interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            Minutes = Convert.ToInt32(interval.TotalMinutes);
                        }
                        else
                        {
                            //interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            interval = new TimeSpan(0, Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Hour), Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Minute), 00, 000);
                            if (Convert.ToDateTime(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).ToString("dd/MM/yyyy")) > Convert.ToDateTime(TxtDate.Text))
                            {
                                original = new DateTime(2015, 4, 2, 0, 0, 0);
                            }
                            else
                            {
                                original = new DateTime(2015, 4, 1, 0, 0, 0);
                            }

                            //  original = new DateTime(2015, 4, 1, 0, 0, 0);
                            original = original.Add(interval);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);



                            if (originalTime1 > threshold1)
                            {
                                updated = new DateTime(2015, 4, 2, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                                Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                            }
                            else
                            {
                                updated = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                                Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                            }
                            //updated = new DateTime(2015, 4, 1, Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour), Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute), 0);
                            //Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        }

                        //subtract lunch hours
                        if (Leave.Rows.Count > 0)
                        {
                            if (LeaveOtLunchDed == 1)
                            {
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                                Minutes -= (DHours * 60) + Dminute;
                            }
                        }
                        else
                        {
                            //--29-12-2017---//
                            //DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                            //Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                            //Minutes -= (DHours * 60) + Dminute;
                            //---End---//
                            if (OTStartTimeRadius > 0)
                            {
                                int Minutes1 = 0;
                                GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                if (GH == "")
                                {
                                    GH = "00";
                                }
                                if (GM == "")
                                {
                                    GM = "00:00";
                                }
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                               // Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                                TimeSpan threshold = TimeSpan.Parse("23:00");
                                TimeSpan originalTime = original.TimeOfDay;

                                if (originalTime > threshold)
                                {
                                    Minutes1 = Convert.ToInt32(updated.Subtract(original).TotalMinutes);
                                }
                                else
                                {
                                    Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                                }

                                if (OTStartTime > 0)
                                {
                                    DateTime OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(120);
                                    int NewOtStartMinutes = Convert.ToInt32(updated.Subtract(OtStartradius).TotalMinutes);
                                    OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                    OtStartradius = OtStartradius.AddMinutes(NewOtStartMinutes);
                                    NewOtStartMinutes = Convert.ToInt32(original.Subtract(OtStartradius).TotalMinutes);

                                    if (NewOtStartMinutes < 0)
                                    {
                                        Minutes1 += NewOtStartMinutes;
                                    }
                                }

                                if (Minutes1 < 0)
                                {
                                    Minutes1 = -Minutes1;
                                    if (Minutes1 < OTStartTimeRadius)
                                    {
                                        Minutes += -Minutes1;
                                    }
                                }
                            }
                        }
                        if (StartTimeOT == 1 && OTStartTimeRadius == 0)
                        {
                            int Minutes1 = 0;
                            GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                            GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                            if (GH == "")
                            {
                                GH = "00";
                            }
                            if (GM == "")
                            {
                                GM = "00:00";
                            }
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                            GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                            original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes1 = Convert.ToInt32(updated.Subtract(original).TotalMinutes);
                            if (Minutes1 > 0)
                            {
                                if (Minutes < 0)
                                {
                                    Minutes = 0;
                                }
                                Minutes += Minutes1;
                            }
                        }

                        if (Minutes > 0)
                        {
                            if (RoundOT == 1)
                            {
                                TimeSpan ts = TimeSpan.FromMinutes(Minutes);
                                int min = 0;
                                var hours = (int)ts.TotalHours;
                                min = ts.Minutes;
                                //if (min > 0 && min <= 15)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                //else if (min > 15 && min <= 45)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 30, 00);
                                //}
                                //else if (min > 45 && min <= 59)
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours + 1, 00, 00);
                                //}
                                //else
                                //{
                                //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                //}
                                if (min > 0 && min <= 29)
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                                else if (min >= 30 && min <= 59)
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 30) + ":00";
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                }
                            }
                            else
                            {
                                //TimeSpan result = TimeSpan.FromMinutes(Minutes);
                                //var hours = (int)result.TotalHours;
                                //var minutes = result.Minutes;
                                //gvAttendance.Rows[count].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", minutes) + ":00";



                                DateTime ShiftEnd, EmpOut, ShiftEnd1;
                                int ShiftEndhour = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour);
                                int ShiftEndmin = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute);
                                ShiftEnd = new DateTime(2015, 4, 1, ShiftEndhour, ShiftEndmin, 0);
                                ShiftEnd1 = new DateTime(2015, 4, 2, ShiftEndhour, ShiftEndmin, 0);
                                int EmpOutHour = Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Hour);
                                int EmpOutmin = Convert.ToInt32(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).Minute);
                                //    EmpOut = new DateTime(2015, 4, 1, EmpOutHour, EmpOutmin, 0);


                                if (Convert.ToDateTime(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).ToString("dd/MM/yyyy")) > Convert.ToDateTime(TxtDate.Text))
                                {
                                    EmpOut = new DateTime(2015, 4, 2, EmpOutHour, EmpOutmin, 0);
                               
                                }
                                else
                                {
                                    EmpOut = new DateTime(2015, 4, 1, EmpOutHour, EmpOutmin, 0);
                                }

                               

                                int df;
                                 if (Convert.ToDateTime(Convert.ToDateTime(gvAttendance.Rows[count].Cells[3].Value).ToString("dd/MM/yyyy")) > Convert.ToDateTime(TxtDate.Text))
                               
                                {
                                     //df = Convert.ToInt16(EmpOut.Subtract(ShiftEnd1).TotalMinutes);
                                    df = Convert.ToInt16(EmpOut.Subtract(ShiftEnd).TotalMinutes);
                                }
                                else
                                {
                                   df = Convert.ToInt16(EmpOut.Subtract(ShiftEnd).TotalMinutes);
                                }


                                //int df = Convert.ToInt16(EmpOut.Subtract(ShiftEnd).TotalMinutes);

                                //int df = Convert.ToInt16(EmpOut.Subtract(ShiftEnd1).TotalMinutes);
                               
                                int Minutes1 = 0;
                                GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                                if (GH == "")
                                {
                                    GH = "00";
                                }
                                if (GM == "")
                                {
                                    GM = "00:00";
                                }
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                //GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                                //Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                                GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);

                                Minutes1 = Convert.ToInt32(updated.Subtract(original).TotalMinutes);
                                if (OTStartTime > 0)
                                {
                                    if (OTStartTime < Minutes1)
                                    {
                                        if (df < 0)
                                        {
                                            df = 0;
                                        }
                                        df = df + Minutes1;
                                    }
                                }
                                TimeSpan result1 = TimeSpan.FromMinutes(df);
                                var hours1 = (int)result1.TotalHours;
                                var minutesw1 = result1.Minutes;

                                if (df > 0)
                                {
                                    string time = string.Format("{0:D2}", hours1) + ":" + string.Format("{0:D2}", minutesw1) + ":00";
                                    gvAttendance.Rows[count].Cells[14].Value = time;
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[14].Value = "00:00:00";
                                }
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[14].Value = "00:00:00";
                        }

                        /******************   OT Hours End   ****************/
                        GH = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                        GM = Convert.ToString(gvAttendance.Rows[count].Cells[2].Value);
                        if (GH == "")
                        {
                            GH = "00";
                        }
                        if (GM == "")
                        {
                            GM = "00:00";
                        }
                        DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                        Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                        GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                        Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                        original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                        updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                        Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                        // DateTime updated = original.Add(new TimeSpan(-DHours, -Dminute, 0));
                        //if (Convert.ToString(gvAttendance.Rows[count].Cells[2].Value) != "" && GH != "00:00:00")
                        //{
                        //    Minutes = (Convert.ToInt32(Convert.ToDateTime(updated).Hour) * 60) + Convert.ToInt32(Convert.ToDateTime(updated).Minute);
                        //}

                        //if (Minutes >= LatePeriod)
                        //{
                        //    gvAttendance.Rows[count].Cells[6].Value = Minutes;
                        //}
                        //else
                        //{
                        //    gvAttendance.Rows[count].Cells[6].Value = 0;
                        //}




                        int late;
                        string b;
                        //if (Convert.ToString(gvAttendance.Rows[count].Cells[17].Value) == "AM")
                        //{
                        //    b = gvAttendance.Rows[count].Cells[16].Value.ToString();
                        //}
                        //else
                        //{
                        b = "00:00";
                        //}
                        late = ((TimeSpan.Parse(b).Hours) * 60) + TimeSpan.Parse(b).Minutes;

                        if (Minutes >= LatePeriod)
                        {
                            if (late > 0)
                            {
                                Minutes = Minutes - late;

                                if (Minutes > 0)
                                {
                                    gvAttendance.Rows[count].Cells[6].Value = Minutes;
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[6].Value = 0;
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[6].Value = Minutes;
                            }
                            //End

                            //added by seenivasan
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["EndTime"]).Minute);
                        }
                    }
                    else
                    {
                        gvAttendance.Rows[count].Cells[6].Value = 0;
                    }

                    var Results5 = from row in WO.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                   select row;
                    Found1.Rows.Clear();
                    if (Results5.Any())
                    {
                        Found1 = Results5.CopyToDataTable();
                    }
                    if (Found1.Rows.Count > 0)
                    {
                        gvAttendance.Rows[count].Cells[6].Value = 0;
                        gvAttendance.Rows[count].Cells[9].Value = "WO";
                        gvAttendance.Rows[count].Cells[14].Value = gvAttendance.Rows[count].Cells[4].Value;
                    }

                    if (Results2.Any())
                    {
                        DTCount2 = Results2.CopyToDataTable();
                    }
                   


                    if (DTCount2.Rows.Count > 0)
                    {
                        if (Convert.ToDouble(gvAttendance.Rows[count].Cells[6].Value) > 0)
                        {
                            if (Convert.ToString(gvAttendance.Rows[count].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[count].Cells[4].Value) != "00:00:00")
                            {
                                gvAttendance.Rows[count].Cells[5].Value = 1 + Convert.ToInt32(DTCount2.Rows[0]["latecount"]);
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[6].Value = 0;
                                gvAttendance.Rows[count].Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[5].Value = 0;
                        }
                    }
                    else
                    {
                        if (gvAttendance.Rows[count].Cells[6].Value != "")
                        {
                            if (Convert.ToDouble(gvAttendance.Rows[count].Cells[6].Value) > 0)
                            {
                                if (Convert.ToString(gvAttendance.Rows[count].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[count].Cells[4].Value) != "00:00:00")
                                {
                                    gvAttendance.Rows[count].Cells[5].Value = 1;
                                }
                                else
                                {
                                    gvAttendance.Rows[count].Cells[6].Value = 0;
                                    gvAttendance.Rows[count].Cells[5].Value = 0;
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[count].Cells[5].Value = 0;
                        }
                    }
                    DTCount1.Rows.Clear();
                }

                if (Leave.Rows.Count > 0)
                {
                    gvAttendance.Rows[count].Cells[14].Value = gvAttendance.Rows[count].Cells[4].Value;
                }

                DataTable Found121 = new DataTable();
                var Results121 = from row in PermissionHours.AsEnumerable()
                                 where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                 select row;
                Found.Rows.Clear();
                if (Results121.Any())
                {
                    Found121 = Results121.CopyToDataTable();
                }
                if (Found121.Rows.Count > 0)
                {
                    if ((Found121.Rows[0]["FromTime"]).ToString() == "09:00")
                    {
                        gvAttendance.Rows[count].Cells[6].Value = 0;
                        gvAttendance.Rows[count].Cells[5].Value = 0;
                    }
                }
                

                var Results101 = from row in LeaveApproval.AsEnumerable()
                                 where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                               select row;
                Found.Rows.Clear();
                if (Results101.Any())
                {
                    Found = Results101.CopyToDataTable();
                }
                if (Found.Rows.Count > 0)
                {

                    for (int LE = 0; LE < Found.Rows.Count; LE++)
                    {

                        if (Found.Rows[LE]["Rcount"].ToString() == "1")
                        {
                            if (Found.Rows[LE]["WorkedTime"].ToString() == "Half Time")
                            {
                                gvAttendance.Rows[count].Cells[9].Value = "Present";
                                gvAttendance.Rows[count].Cells[10].Value = Found.Rows[LE]["WorkedTime"];
                                gvAttendance.Rows[count].Cells[12].Value = Found.Rows[LE]["TypeOfLeave"];
                            }
                            else
                            {
                                gvAttendance.Rows[count].Cells[9].Value = Found.Rows[LE]["TypeOfLeave"];
                                gvAttendance.Rows[count].Cells[10].Value = Found.Rows[LE]["WorkedTime"];
                                gvAttendance.Rows[count].Cells[12].Value = Found.Rows[LE]["Ifhalfday"];
                            }

                        }
                        else if (Found.Rows[LE]["Rcount"].ToString() == "2")
                        {
                            gvAttendance.Rows[count].Cells[9].Value = Found.Rows[0]["TypeOfLeave"];
                            gvAttendance.Rows[count].Cells[10].Value = Found.Rows[LE]["WorkedTime"];
                            //gvAttendance.Rows[count].Cells[12].Value = Found.Rows[LE]["TypeOfLeave"];
                        }
                    }
                }
                DataTable Found122 = new DataTable();
                var Results102 = from row in ODApproval.AsEnumerable()
                                 where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[count].Cells[0].Value)))
                                 select row;
                Found122.Rows.Clear();
                if (Results102.Any())
                {
                    Found122 = Results102.CopyToDataTable();
                }
                if (Found122.Rows.Count > 0)
                {

                    for (int LE = 0; LE < Found122.Rows.Count; LE++)
                    {

                        //if (Found.Rows[LE]["WorkedTime"].ToString() == "Half Time")
                        //{
                        gvAttendance.Rows[count].Cells[9].Value = Found122.Rows[LE]["TypeOfLeave"];
                        gvAttendance.Rows[count].Cells[10].Value = "Full Time";

                        //}

                    }
                }


                ////////////////////

                string status = Convert.ToString(gvAttendance.Rows[count].Cells[9].Value).Trim();
                string timeType = Convert.ToString(gvAttendance.Rows[count].Cells[10].Value).Trim();
                string strWorkingHrs = Convert.ToString(gvAttendance.Rows[count].Cells[4].Value).Trim();
                string ShiftCode = Convert.ToString(gvAttendance.Rows[count].Cells[15].Value).Trim();
               // string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value).Trim(), "ProcessDate", TxtDate.Text);
                DateTime processDate = Convert.ToDateTime(TxtDate.Text);
                string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value).Trim(), "ProcessDate", processDate.ToString("yyyy-MM-dd"));// safe SQL format);
                String RotationalShift = SW.SWGet_Name("RotationalShift", "tbl_employeemaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[count].Cells[0].Value).Trim());
                TimeSpan workingHrs;

                if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                {
                    if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                    {
                        TimeSpan threshold = TimeSpan.Parse("08:00:00");
                        if (threshold > workingHrs)
                        {
                            gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Violet;
                            gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Violet;

                            gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Violet;
                            gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Violet;
                        }
                    }
                }

                if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Green;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Green;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Green;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Green;
                }
                else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Blue;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Blue;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Blue;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Blue;
                }
                else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Blue;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Blue;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Blue;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Blue;
                }
                else if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Yellow;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Yellow;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Yellow;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Yellow;
                }
                else if (status.Equals("Absent", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Red;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Red;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Red;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Red;
                }
              
                else
                {
                    gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.White;
                    gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.White;

                    gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.White;
                    gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.White; 
                }

               
                    if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                    {
                        TimeSpan threshold = TimeSpan.Parse("10:00:00");
                        if (workingHrs > threshold)
                        {
                            gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Orange;
                            gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Orange;

                            gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Orange;
                            gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Orange;
                        }
                    }
                    //if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                    //{
                    //    if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                    //    {
                    //        TimeSpan threshold = TimeSpan.Parse("08:00:00");
                    //        if (threshold > workingHrs)
                    //        {
                    //            gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.Violet;
                    //            gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.Violet;

                    //            gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.Violet;
                    //            gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.Violet;
                    //        }
                    //    }
                    //}
                 if (RotationalShift == "1")
                 {
                     if (ShiftCode != ShiftCode1)
                     {
                         gvAttendance.Rows[count].Cells[0].Style.BackColor = Color.SkyBlue;
                         gvAttendance.Rows[count].Cells[0].Style.SelectionBackColor = Color.SkyBlue;

                         gvAttendance.Rows[count].Cells[9].Style.BackColor = Color.SkyBlue;
                         gvAttendance.Rows[count].Cells[9].Style.SelectionBackColor = Color.SkyBlue;
                     }
                 }


                ///////////////////


                //if (Leave.Rows.Count > 0)
                //{
                //    gvAttendance.Rows[count].Cells[5].Value = "0";
                //    gvAttendance.Rows[count].Cells[6].Value = "0";
                //    if (Leave1.Rows.Count > 0)
                //    {
                //        gvAttendance.Rows[count].Cells[9].Value = "HO";
                //    }
                //    else
                //    {
                //        gvAttendance.Rows[count].Cells[9].Value = "WO";
                //    }
                //    gvAttendance.Rows[count].Cells[10].Value = "Full Time";
                //    gvAttendance.Rows[count].Cells[12].Value = "";
                //}


            }


        }

        private void TxtDate_TextChanged(object sender, EventArgs e)
        {
            try
            {

                if (TxtDate.Text.Length == 10)
                {
                    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                    {
                        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                        TxtDate.Clear();
                        gvAttendance.Rows.Clear();
                        return;
                    }
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                        {
                            TxtDate.Text = "";
                            gvAttendance.Rows.Clear();
                            TxtDate.Focus();

                        }
                        else
                        {
                           // AttendatesList();
                        }
                    }
                    else
                    {
                        DataSet ds = new DataSet();
                        ds = BlayerObj.ShowAttendanceDetails(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "Date");

                        gvAttendance.Rows.Clear();
                        DtDetail = ds.Tables[1];
                    }
                    gvAttendance.Rows.Clear();
                }
                TxtTotalPresent.Text = TotalPresent.ToString();
                TxtTotalAbsent.Text = TotalAbsent.ToString();
                TxtTotalHafDay.Text = TotalHalfDay.ToString();
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SearchDPT_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSEmpType.Text == "")
                {
                    MessageBox.Show("Employee Type Should Not Be Empty", CompanyName);
                }
                else
                {
                    TxtSDate.Text = Convert.ToDateTime(SearchDPT.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDate, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSDate.Text != "")
                {
                    if (TxtSDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSDate.Text);
                        TxtSDate.Clear();
                        TxtSDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    GrdSAttendance.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectAttendance(TxtSDate.Text, "Select",CmbEmpType.Text,"");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSAttendance.Rows.Add();
                            GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                            GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                            
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text != "")
                {
                    GrdSAttendance.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectAttendance(TxtSDate.Text, "TextChange","","");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSAttendance.Rows.Add();
                            GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                            GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Date, String Type, String EmpType, String LocationCode)
        {
           
                TotalPresent = 0; TotalAbsent = 0; TotalHalfDay = 0;
                GrdSAttendance.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectAttendance(Date, "Select", EmpType, LocationCode);
                DataTable PermissionHours = BL.SelectAttendance(TxtDate.Text, "ViwPermissionHours", "", "");
                gvAttendance.Rows.Clear();
                DataTable Found = new DataTable();
                for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
                {
                    gvAttendance.Rows.Add();
                    gvAttendance.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"];
                    var Results1 = from row in PermissionHours.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value)))
                                   select row;
                    Found.Rows.Clear();
                    if (Results1.Any())
                    {
                        Found = Results1.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        gvAttendance.Rows[i].Cells[16].Value = Found.Rows[0]["TotalHours"];
                    }
                    else
                    {
                        gvAttendance.Rows[i].Cells[16].Value = TimeSpan.FromMinutes(0);
                    }
                    gvAttendance.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"];
                    gvAttendance.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["FirstInTime"];
                    gvAttendance.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["LastOutTime"];
                    gvAttendance.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["WorkingHours"];
                    gvAttendance.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["LateCount"];
                    gvAttendance.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["LateMinute"];
                    gvAttendance.Rows[i].Cells[12].Value = SelectDtData.Rows[i]["IfHalfDay"];
                    gvAttendance.Rows[i].Cells[13].Value = SelectDtData.Rows[i]["LessThen8HrsTime"];
                    gvAttendance.Rows[i].Cells[14].Value = SelectDtData.Rows[i]["OTHours"];
                    gvAttendance.Rows[i].Cells[15].Value = SelectDtData.Rows[i]["ShiftCode"];

                    if ((Convert.ToString(SelectDtData.Rows[i]["FirstInTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["LastOutTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["WorkingHours"]) == ""))
                    {
                        gvAttendance.Rows[i].Cells[8].Value = "User";
                    }
                    else
                    {
                        gvAttendance.Rows[i].Cells[8].Value = "System";
                    }
                    gvAttendance.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["AttendanceStatus"];
                    gvAttendance.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["WorkedHalfTime"];
                    gvAttendance.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["LessThen8HrsWorked"];
                    if (Convert.ToString(gvAttendance.Rows[i].Cells[9].Value) == "Present")
                    {
                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.LightGreen;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.LightGreen;
                        if (Convert.ToString(gvAttendance.Rows[i].Cells[10].Value) == "Full Time")
                        {
                            TotalPresent++;
                        }
                        else
                        {
                            TotalHalfDay++;
                        }
                    }
                    else
                    {
                        TotalAbsent++;
                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.White;
                    }
                    if (Convert.ToString(gvAttendance.Rows[i].Cells[11].Value) != "")
                    {
                        gvAttendance.Rows[i].DefaultCellStyle.BackColor = Color.White;
                        gvAttendance.Rows[i].DefaultCellStyle.SelectionBackColor = Color.White;
                    }
                    TxtLocationCode.Text = SelectDtData.Rows[i]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    CmbEmpType.Text = SelectDtData.Rows[i]["EmployeeType"].ToString();


                    ////////////////////

                    string status = Convert.ToString(gvAttendance.Rows[i].Cells[9].Value).Trim();
                    string timeType = Convert.ToString(gvAttendance.Rows[i].Cells[10].Value).Trim();
                    string strWorkingHrs = Convert.ToString(gvAttendance.Rows[i].Cells[4].Value).Trim();
                 
                    string ShiftCode = Convert.ToString(gvAttendance.Rows[i].Cells[15].Value).Trim();
                  //  string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim(), "ProcessDate", TxtDate.Text);
                    DateTime processDate = Convert.ToDateTime(TxtDate.Text);
                    string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim(), "ProcessDate", processDate.ToString("yyyy-MM-dd"));// safe SQL format);

                    String RotationalShift = SW.SWGet_Name("RotationalShift", "tbl_employeemaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim());

                    TimeSpan workingHrs;

                    if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                    {
                        if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                        {
                            TimeSpan threshold = TimeSpan.Parse("08:00:00");
                            if (threshold > workingHrs)
                            {
                                gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Violet;
                                gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Violet;

                                gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Violet;
                                gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Violet;
                            }
                        }
                    }

                    if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Green;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Green;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Green;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Green;
                    }
                    else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Blue;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Blue;
                    }
                    else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Blue;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Blue;
                    }
                    else if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Yellow;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Yellow;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Yellow;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Yellow;
                    }
                    else if (status.Equals("Absent", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Red;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Red;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Red;
                    }
                  
               
                    else
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.White;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.White;
                    }

                     if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                    {
                        TimeSpan threshold = TimeSpan.Parse("10:00:00");
                        if (workingHrs > threshold)
                        {
                            gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Yellow;
                            gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Yellow;

                            gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Yellow;
                            gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Yellow;
                        }
                    }

                     //if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                     //{
                     //    if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                     //    {
                     //        TimeSpan threshold = TimeSpan.Parse("08:00:00");
                     //        if (threshold > workingHrs)
                     //        {
                     //            gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Violet;
                     //            gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Violet;

                     //            gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Violet;
                     //            gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Violet;
                     //        }
                     //    }
                     //}
                     if (RotationalShift == "1")
                     {
                         if (ShiftCode != ShiftCode1)
                         {
                             gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.SkyBlue;
                             gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.SkyBlue;

                             gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.SkyBlue;
                             gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.SkyBlue;
                         }
                     }



                    ///////////////////
                }
                TxtTotalPresent.Text = TotalPresent.ToString();
                TxtTotalAbsent.Text = TotalAbsent.ToString();
                TxtTotalHafDay.Text = TotalHalfDay.ToString();

            }
       

        public void DisplayDtTable1(String Date, String Type,String EmpType,String LocationCode)
        {
              TotalPresent = 0; TotalAbsent = 0; TotalHalfDay = 0;
                GrdSAttendance.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectAttendance(Date, Type,EmpType,LocationCode);
                DataTable PermissionHours = BL.SelectAttendance(TxtDate.Text, "ViwPermissionHours", "", "");
                //DataSet ds = new DataSet();
                //ds = BlayerObj.ShowAttendanceDetails(Date);

                //DtDetail = ds.Tables[1];

                gvAttendance.Rows.Clear();
                DataTable Found = new DataTable();
                for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
                {
                    gvAttendance.Rows.Add();
                    gvAttendance.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"];
                    var Results1 = from row in PermissionHours.AsEnumerable()
                                   where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value)))
                                   select row;
                    Found.Rows.Clear();
                    if (Results1.Any())
                    {
                        Found = Results1.CopyToDataTable();
                    }
                    if (Found.Rows.Count > 0)
                    {
                        gvAttendance.Rows[i].Cells[16].Value = Found.Rows[0]["TotalHours"];
                    }
                    else
                    {
                        gvAttendance.Rows[i].Cells[16].Value = TimeSpan.FromMinutes(0);
                    }
                    gvAttendance.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"];
                    gvAttendance.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["FirstInTime"];
                    gvAttendance.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["LastOutTime"];
                    gvAttendance.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["WorkingHours"];
                    gvAttendance.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["LateCount"];
                    gvAttendance.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["LateMinute"];
                    gvAttendance.Rows[i].Cells[12].Value = SelectDtData.Rows[i]["IfHalfDay"];
                    gvAttendance.Rows[i].Cells[14].Value = SelectDtData.Rows[i]["OTHours"];
                    gvAttendance.Rows[i].Cells[15].Value = SelectDtData.Rows[i]["ShiftCode"];
                    gvAttendance.Rows[i].Cells[13].Value = SelectDtData.Rows[i]["LessThen8HrsTime"];


                    if ((Convert.ToString(SelectDtData.Rows[i]["FirstInTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["LastOutTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["WorkingHours"]) == ""))
                    {
                        gvAttendance.Rows[i].Cells[8].Value = "User";
                    }
                    else
                    {
                        gvAttendance.Rows[i].Cells[8].Value = "System";
                    }
                    gvAttendance.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["AttendanceStatus"];
                    gvAttendance.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["WorkedHalfTime"];
                    gvAttendance.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["LessThen8HrsWorked"];
                    if (Convert.ToString(gvAttendance.Rows[i].Cells[9].Value) == "Present")
                    {
                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.LightGreen;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.LightGreen;
                        if (Convert.ToString(gvAttendance.Rows[i].Cells[10].Value) == "Full Time")
                        {
                            TotalPresent++;
                        }
                        else
                        {
                            TotalHalfDay++;
                        }
                    }
                    else
                    {
                        TotalAbsent++;
                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.White;
                    }
                    if (Convert.ToString(gvAttendance.Rows[i].Cells[11].Value) != "")
                    {
                        gvAttendance.Rows[i].DefaultCellStyle.BackColor = Color.White;
                        gvAttendance.Rows[i].DefaultCellStyle.SelectionBackColor = Color.White;
                    }
                    TxtLocationCode.Text = SelectDtData.Rows[i]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    CmbEmpType.Text = SelectDtData.Rows[i]["EmployeeType"].ToString();


                    ////////////////////

                    string status = Convert.ToString(gvAttendance.Rows[i].Cells[9].Value).Trim();
                    string timeType = Convert.ToString(gvAttendance.Rows[i].Cells[10].Value).Trim();
                    string strWorkingHrs = Convert.ToString(gvAttendance.Rows[i].Cells[4].Value).Trim();
                    string ShiftCode = Convert.ToString(gvAttendance.Rows[i].Cells[15].Value).Trim();
                   // string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim(), "ProcessDate", TxtDate.Text);

                    DateTime processDate = Convert.ToDateTime(TxtDate.Text);
                    string ShiftCode1 = SW.SWGet_NameTwo("ShiftCode", "Tbl_RotationalShiftTrans", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim(), "ProcessDate", processDate.ToString("yyyy-MM-dd"));// safe SQL format);
                    String RotationalShift = SW.SWGet_Name("RotationalShift", "tbl_employeemaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[i].Cells[0].Value).Trim());

                    TimeSpan workingHrs;

                    if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                    {
                        if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                        {
                            TimeSpan threshold = TimeSpan.Parse("08:00:00");
                            if (threshold > workingHrs)
                            {
                                gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Violet;
                                gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Violet;

                                gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Violet;
                                gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Violet;
                            }
                        }
                    }


                    if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Green;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Green;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Green;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Green;
                    }
                    else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Blue;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Blue;
                    }
                    else if (status.Equals("OD", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Blue;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Blue;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Blue;
                    }
                    else if (status.Equals("Present", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Half Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Yellow;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Yellow;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Yellow;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Yellow;
                    }
                    else if (status.Equals("Absent", StringComparison.OrdinalIgnoreCase) && timeType.Equals("Full Time", StringComparison.OrdinalIgnoreCase))
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Red;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Red;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Red;
                    }
                   
                    else
                    {
                        gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.White;

                        gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.White;
                        gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.White;
                    }

                      if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                    {
                        TimeSpan threshold = TimeSpan.Parse("10:00:00");
                        if (workingHrs > threshold)
                        {
                            gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Yellow;
                            gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Yellow;

                            gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Yellow;
                            gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Yellow;
                        }
                    }

                      //if (status.Equals("Present", StringComparison.OrdinalIgnoreCase))
                      //{
                      //    if (TimeSpan.TryParse(strWorkingHrs, out workingHrs))
                      //    {
                      //        TimeSpan threshold = TimeSpan.Parse("08:00:00");
                      //        if (threshold > workingHrs)
                      //        {
                      //            gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.Violet;
                      //            gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.Violet;

                      //            gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.Violet;
                      //            gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.Violet;
                      //        }
                      //    }
                      //}
                      if (RotationalShift == "1")
                      {
                          if (ShiftCode != ShiftCode1)
                          {
                              gvAttendance.Rows[i].Cells[0].Style.BackColor = Color.SkyBlue;
                              gvAttendance.Rows[i].Cells[0].Style.SelectionBackColor = Color.SkyBlue;

                              gvAttendance.Rows[i].Cells[9].Style.BackColor = Color.SkyBlue;
                              gvAttendance.Rows[i].Cells[9].Style.SelectionBackColor = Color.SkyBlue;
                          }
                      }



                    ///////////////////
                }
                TxtTotalPresent.Text = TotalPresent.ToString();
                TxtTotalAbsent.Text = TotalAbsent.ToString();
                TxtTotalHafDay.Text = TotalHalfDay.ToString();

           
        }

        private void FrmAttendance_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Attendance");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void gvAttendance_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
           
        }
        private void gvAttendance_Validated(object sender, EventArgs e)
        {
           
          
        }

        private void gvAttendance_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
          
        }

        private void dpkAttendanceDate_Validated(object sender, EventArgs e)
        {
            try
            {

                if (TxtDate.Text.Length == 10)
                {
                    if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                    {
                        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                        TxtDate.Clear();
                        gvAttendance.Rows.Clear();
                        return;
                    }
                    if (StrAction == "Save")
                    {

                        if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                        {
                            TxtDate.Text = "";
                            gvAttendance.Rows.Clear();
                            TxtDate.Focus();

                        }
                        else
                        {
                            //AttendatesList();
                        }

                    }
                    else
                    {
                        DataSet ds = new DataSet();
                        ds = BlayerObj.ShowAttendanceDetails(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "Date");

                        gvAttendance.Rows.Clear();
                        DtDetail = ds.Tables[1];
                    }
                }
                TxtTotalPresent.Text = TotalPresent.ToString();
                TxtTotalAbsent.Text = TotalAbsent.ToString();
                TxtTotalHafDay.Text = TotalHalfDay.ToString();
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmAttendance_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Attendance", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Attendance", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbSEmpType.Text == "")
                {
                    MessageBox.Show("Employee Type Should Not Be Empty", CompanyName);
                }
                else
                {
                    if (TxtSDate.Text != "")
                    {
                        if (CmbSEmpType.Text == "Contractor")
                        {
                            FlexEditAtten.Rows.Count = 1;
                            DataTable dt = new DataTable();
                            dt = BL.SelectAttendance(TxtSDate.Text, "TextChange1", "","");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexEditAtten.Rows.Add();
                                    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();                                  
                                    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                                    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                                }
                            }
                        }
                        else
                        {
                            FlexEditAtten.Rows.Count = 1;
                            DataTable dt = new DataTable();
                            dt = BL.SelectAttendance(TxtSDate.Text, "TextChange2", "","");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexEditAtten.Rows.Add();
                                    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                                    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                                    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                                }
                            }

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code Should not be empty");
                    TxtLocationCode.Focus();
                }
                SW.VisibleF1Hlp(LblDate, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Attendance");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblF1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblF1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Attendance");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Attendance");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbEmpType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbEmpType.Text == "Contractor")
                    {
                        if (TxtDate.Text.Length == 10)
                        {
                            if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                            {
                                MessageBox.Show("Date should not be greater then current date", CompanyName);
                                TxtDate.Clear();
                                gvAttendance.Rows.Clear();
                                return;
                            }
                            if (StrAction == "Save")
                            {
                                if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                                {
                                    TxtDate.Text = "";
                                    gvAttendance.Rows.Clear();
                                    TxtDate.Focus();

                                }
                                else
                                {
                                    //AttendatesList();
                                    //AttendatesList1();
                                }
                            }
                            else
                            {
                                DataSet ds = new DataSet();
                                ds = BlayerObj.ShowAttendanceDetails(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "Date");

                                gvAttendance.Rows.Clear();
                                DtDetail = ds.Tables[1];
                            }
                        }
                    }
                    else
                    {
                        if (TxtDate.Text.Length == 10)
                        {
                            if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                            {
                                MessageBox.Show("Date should not be greater then current date", CompanyName);
                                TxtDate.Clear();
                                gvAttendance.Rows.Clear();
                                return;
                            }
                            if (StrAction == "Save")
                            {
                                if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                                {
                                    TxtDate.Text = "";
                                    gvAttendance.Rows.Clear();
                                    TxtDate.Focus();

                                }
                                else
                                {
                                    //AttendatesList();
                                    //AttendatesList1();
                                }

                            }
                            else
                            {
                                DataSet ds = new DataSet();
                                ds = BlayerObj.ShowAttendanceDetails(Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "Date");
                                gvAttendance.Rows.Clear();
                                DtDetail = ds.Tables[1];
                            }
                        }

                    }
                }


            }
            //}

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbSEmpType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbSEmpType.Text == "Contractor")
            {
                //FlexEditAtten.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectAttendance("", "EmployeeType1", "", "");
                // dt = BL.SelectAttendance("", "Fill", "", "");
                if (dt.Rows.Count > 0)
                {
                    FlexEditAtten.DataSource = dt;
                    SW.SWRowHeaderNocomp(FlexEditAtten);
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    FlexEditAtten.Rows.Add();
                    //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                    //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                    //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                    //}
                }
                FlexEditAtten.ClearFilter(1);
                FlexEditAtten.ClearFilter(2);
                FlexEditAtten.ClearFilter(3);
                

                //GrdSAttendance.Rows.Clear();
                //DataTable dt = new DataTable();
                //dt = BL.SelectAttendance("", "EmployeeType1","","");
                //if (dt.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        GrdSAttendance.Rows.Add();
                //        GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                //        GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                //        GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");

                //    }
                //}
            }
            else
            {
                if (CmbSEmpType.Text == "Company")
                {
                    //FlexEditAtten.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectAttendance("", "EmployeeType2", "", "");
                    // dt = BL.SelectAttendance("", "Fill", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        FlexEditAtten.DataSource = dt;
                        SW.SWRowHeaderNocomp(FlexEditAtten);

                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    FlexEditAtten.Rows.Add();
                        //    FlexEditAtten[i + 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                        //    FlexEditAtten[i + 1, 2] = dt.Rows[i]["LocationName"].ToString();
                        //    FlexEditAtten[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                        //}
                    }
                    FlexEditAtten.ClearFilter(1);
                    FlexEditAtten.ClearFilter(2);
                    FlexEditAtten.ClearFilter(3);
                    SW.SWRowHeaderNocomp(FlexEditAtten);

                    //GrdSAttendance.Rows.Clear();
                    //DataTable dt = new DataTable();
                    //dt = BL.SelectAttendance("", "EmployeeType2", "","");
                    //if (dt.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < dt.Rows.Count; i++)
                    //    {
                    //        GrdSAttendance.Rows.Add();
                    //        GrdSAttendance.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                    //        GrdSAttendance.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                    //        GrdSAttendance.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["AttendanceDate"].ToString()).ToString("dd/MM/yyyy");
                    //    }
                    //}
                }
            }
        }

        private void FrmAttendance_FormClosing_1(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("HR", "Attendance");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtDate.Text != "")
            {
                MdlAuto.Attendancerefresh = 0;
                BeforeAfter.Rows.Clear();
                DetectionBeforeAfter.Rows.Clear();
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataThree("Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text) == false)
                    {
                        TxtDate.Text = "";
                        gvAttendance.Rows.Clear();
                        TxtDate.Focus();
                        return;
                    }
                    if (Convert.ToString(SW.SWGet_NameTwo("AttendanceDate", "Tbl_Attendance", "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text)) != "")
                    {
                        DateTime a = Convert.ToDateTime(TxtDate.Text).AddDays(-1);
                        if (Convert.ToString(SW.SWGet_NameThree("AttendanceDate", "Tbl_Attendance", "AttendanceDate", a.ToString("yyyy-MM-dd"), "EmployeeType", CmbEmpType.Text, "LocationCode", TxtLocationCode.Text)) == "")
                        {
                            MessageBox.Show("Please process previous day attendance", SW.strCompanyName);
                            return;
                        }
                    }
                }
                BtnProcess.Enabled = false;

                string RoundOtstr = Convert.ToString(SW.SWGet_Name("RoundOT", "RuleEngineHd", "RoundOT", "1"));
                if (RoundOtstr == "1")
                {
                    RoundOT = 1;
                }
                else
                {
                    RoundOT = 0;
                }
                string StratTimeotstr = Convert.ToString(SW.SWGet_Name("StartTimeOT", "RuleEngineHd", "StartTimeOT", "1"));
                if (StratTimeotstr == "1")
                {
                    StartTimeOT = 1;
                }
                else
                {
                    StartTimeOT = 0;
                }
                string WorkedHalfTimestr = Convert.ToString(SW.SWGet_Name("WorkHalfTime", "RuleEngineHd", "1", "1"));
                if (WorkedHalfTimestr != "")
                {
                    Workedhalftime = Convert.ToInt16(WorkedHalfTimestr);
                }
                string PresentHoursStr = Convert.ToString(SW.SWGet_Name("PersentHours", "RuleEngineHd", "1", "1"));
                if (PresentHoursStr != "")
                {
                    PresentHours = Convert.ToInt16(PresentHoursStr);
                }
                string LeaveOtLunchDedStr = Convert.ToString(SW.SWGet_Name("LeaveOtLunchDedution", "RuleEngineHd", "1", "1"));
                if (LeaveOtLunchDedStr != "")
                {
                    LeaveOtLunchDed = Convert.ToInt16(LeaveOtLunchDedStr);
                }
                string OTStartTimeRadiusStr = Convert.ToString(SW.SWGet_Name("OtStartTime", "RuleEngineHd", "1", "1"));
                if (OTStartTimeRadiusStr != "")
                {
                    OTStartTimeRadius = Convert.ToInt16(OTStartTimeRadiusStr);
                }
                string OTStartTimeStr = Convert.ToString(SW.SWGet_Name("OtStartTimeRadius", "RuleEngineHd", "1", "1"));
                if (OTStartTimeStr != "")
                {
                    OTStartTime = Convert.ToInt16(OTStartTimeStr);
                }

                //if (BtnSubmit.Text == "&Submit")
                //{
                DataTable Dtrotationalshift = new DataTable();
                DataTable DtCheck = new DataTable();
                Dtrotationalshift = BL.SelectAttendance("", "ChkRotationalshift", "", TxtLocationCode.Text);
                if (Dtrotationalshift.Rows.Count > 0)
                {

                    GrdRotationalShift.Rows.Count = 1;
                    for (int i = 0; i < Dtrotationalshift.Rows.Count; i++)
                    {
                        DtCheck = BL.SelectAttendance(TxtDate.Text, "ChkRotatshift", Convert.ToString(Dtrotationalshift.Rows[i]["Employeecode"]), TxtLocationCode.Text);
                        if (DtCheck.Rows.Count <= 0)
                        {
                            GrdRotationalShift.Rows.Add();
                            GrdRotationalShift[GrdRotationalShift.Rows.Count - 1, 1] = Dtrotationalshift.Rows[i]["Employeecode"];
                            GrdRotationalShift[GrdRotationalShift.Rows.Count - 1, 2] = SW.SWGet_Name("EmployeeName", "Tbl_Employeemaster", "Employeecode", Convert.ToString(Dtrotationalshift.Rows[i]["Employeecode"]));
                        }
                    }
                    //GrdRotationalShift.AutoSizeCols();
                    SW.SWRowHeaderNoComp(GrdRotationalShift);
                    if (GrdRotationalShift.Rows.Count > 1)
                    {
                        GrpRotation.Visible = true;
                        gvAttendance.Visible = false;
                        GrpDetails.Visible = false;
                        MessageBox.Show("Please process the Rotational shift for the below Employees", SW.strCompanyName);
                        return;
                    }

                }

                Dtrotationalshift = BL.SelectAttendance2(Convert.ToDateTime(TxtDate.Text).AddDays(1).ToString("dd/MM/yyyy"),"","","","","NextDayShift");
                if (Dtrotationalshift.Rows.Count > 0)
                {
                    MessageBox.Show("Please process the Rotational shift for next day employees", SW.strCompanyName);
                    BtnSubmit.Enabled = true;
                    return;
                }
                //}

                AttendatesList();
                AttendatesList1();

                DataTable Leave = new DataTable();
                DataTable LeaveNew = new DataTable();
                Leave = BL.SelectAttendance(TxtDate.Text, "BEFOREORAFTERWO", "", "");
                if (Leave.Rows.Count > 0)
                {
                    for (int i = 0; i <= gvAttendance.Rows.Count - 1; i++)
                    {
                        var LeaveLinq = from row in Leave.AsEnumerable()
                                        where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[i].Cells[0].Value)))
                                        select row;
                        if (LeaveLinq.Any())
                        {
                            LeaveNew = LeaveLinq.CopyToDataTable();
                        }
                        if (LeaveNew.Rows.Count > 0)
                        {
                            DRow = BeforeAfter.NewRow();
                            DRow["AttendanceDate"] = Convert.ToDateTime(TxtDate.Text).AddDays(-1).ToString("dd/MM/yyyy");
                            DRow["DedutionDate"] = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
                            DRow["EmployeeCode"] = Convert.ToString(gvAttendance.Rows[i].Cells[0].Value);
                            DRow["AttendanceStatus"] = Convert.ToString(gvAttendance.Rows[i].Cells[9].Value);
                            DRow["ConditionalStatus"] = "Absent";
                            DRow["ModifiedStatus"] = "";
                            BeforeAfter.Rows.Add(DRow);
                            gvAttendance.Rows[i].Cells[9].Value = "Absent";
                        }
                        LeaveNew.Rows.Clear();
                    }
                }
                DtLeaveopening = BL.SelectAttendance(TxtDate.Text, "LeaveCalNow", "", "");

                if (BtnSubmit.Text != "&Submit")
                {
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectAttendance(TxtDate.Text, "Select1", CmbEmpType.Text, TxtLocationCode.Text);

                    for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
                    {
                        gvAttendance.Rows.Add();
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value = SelectDtData.Rows[i]["FirstInTime"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[3].Value = SelectDtData.Rows[i]["LastOutTime"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value = SelectDtData.Rows[i]["WorkingHours"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = SelectDtData.Rows[i]["LateCount"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = SelectDtData.Rows[i]["LateMinute"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value = SelectDtData.Rows[i]["IfHalfDay"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[13].Value = SelectDtData.Rows[i]["LessThen8HrsTime"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = SelectDtData.Rows[i]["OTHours"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[15].Value = SelectDtData.Rows[i]["ShiftCode"];

                        if ((Convert.ToString(SelectDtData.Rows[i]["FirstInTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["LastOutTime"]) == "") && (Convert.ToString(SelectDtData.Rows[i]["WorkingHours"]) == ""))
                        {
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[8].Value = "User";
                        }
                        else
                        {
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[8].Value = "System";
                        }
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = SelectDtData.Rows[i]["AttendanceStatus"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = SelectDtData.Rows[i]["WorkedHalfTime"];
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[11].Value = SelectDtData.Rows[i]["LessThen8HrsWorked"];
                        if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) == "Present")
                        {
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.BackColor = Color.LightGreen;
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.SelectionBackColor = Color.LightGreen;
                            if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value) == "Full Time")
                            {
                                TotalPresent++;
                            }
                            else
                            {
                                TotalHalfDay++;
                            }
                        }
                        else
                        {
                            TotalAbsent++;
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.BackColor = Color.White;
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.SelectionBackColor = Color.White;
                        }
                        if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[11].Value) != "")
                        {
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].DefaultCellStyle.BackColor = Color.White;
                            gvAttendance.Rows[gvAttendance.Rows.Count - 2].DefaultCellStyle.SelectionBackColor = Color.White;
                        }
                    }
                }

                TxtTotalPresent.Text = TotalPresent.ToString();
                TxtTotalAbsent.Text = TotalAbsent.ToString();
                TxtTotalHafDay.Text = TotalHalfDay.ToString();
                BtnProcess.Enabled = true;
            }
            else
            {
                MessageBox.Show("Choose The Date", SW.strCompanyName);
                TxtDate.Focus();
            }
        }

        private void AttendatesList1()
        {

            DataTable DTCount = new DataTable();
            DataTable LateCount = new DataTable();
            DataTable Found = new DataTable();
            DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
            DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
            DataTable PermissionHours = BL.SelectAttendance(TxtDate.Text, "ViwPermissionHours", "", "");
            DataSet ds1 = new DataSet();
            String Location = TxtLocationCode.Text;
            String datejoin = Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd");
            if (CmbEmpType.Text == "Contractor")
            {
                ds1 = BlayerObj.ShowAttendanceLocationNight(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date");
            }
            else
            {
                ds1 = BlayerObj.ShowAttendanceLocation1Night(TxtLocationCode.Text, Convert.ToDateTime(TxtDate.Text).ToString("dd/MMM/yyyy"), datejoin, "Date");
            }
            if (ds1.Tables[1].Rows.Count > 0)
            {
                var result1 = DtDetail.AsEnumerable()
                            .Union(ds1.Tables[1].AsEnumerable()).CopyToDataTable();
                DtDetail = result1.AsDataView().ToTable();
            }
            for (int i = 0; i < ds1.Tables[0].Rows.Count; i++)
            {
                gvAttendance.Rows.Add();
                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value = ds1.Tables[0].Rows[i]["EmployeeCode"];
                String FILO = "0";
               // FILO = SW.SWGet_Name("FirstInLastOut", "Tbl_EmployeeMaster", "EmployeeCode", ds1.Tables[0].Rows[i]["EmployeeCode"].ToString());
                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[1].Value = ds1.Tables[0].Rows[i]["EmployeeName"];
                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[15].Value = ds1.Tables[0].Rows[i]["ShiftCode"];

                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["InTime"]).ToString("dd/MM/yyyy HH:mm:ss");
                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[3].Value = Convert.ToDateTime(ds1.Tables[0].Rows[i]["OutTime"]).ToString("dd/MM/yyyy HH:mm:ss");

                //gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value = ds1.Tables[0].Rows[i]["InTime"].ToString();
                //gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[3].Value = ds1.Tables[0].Rows[i]["OutTime"].ToString();
                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value = ds1.Tables[0].Rows[i]["WorkIngHrs"];

                var Results3 = from row in PermissionHours.AsEnumerable()
                               where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value)))
                               select row;
                Found.Rows.Clear();
                if (Results3.Any())
                {
                    Found = Results3.CopyToDataTable();
                }
                if (Found.Rows.Count > 0)
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[16].Value = Found.Rows[0]["TotalHours"];
                }
                else
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[16].Value = TimeSpan.FromMinutes(0);
                }

                //TGH = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value);
                //TGM = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value);
                //TGS = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value);
                //if (TGH == "")
                //{
                //    TGH = "00";
                //}
                //if (TGM == "")
                //{
                //    TGM = "00:00";
                //}
                //if (TGS == "")
                //{
                //    TGS = "00:00:00";
                //}

                //TotalChkH = Convert.ToInt32((TGH).ToString().Substring(0, 2));
                //TotalChkM = Convert.ToInt32((TGM).ToString().Substring(3, 2));
                //TotalChkS = Convert.ToInt32((TGS).ToString().Substring(6, 2));

                //if (TotalChkS > 0)
                //{
                //    TimeSpan Chk = new TimeSpan(0, TotalChkH, TotalChkM + 1, 00, 000);
                //    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value = Chk;
                //    TotalChkM += 1;
                //}

                //TGH1 = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[16].Value.ToString().Substring(0, 2));
                //TGM1 = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[16].Value.ToString().Substring(3, 2));

                //TimeSpan New = new TimeSpan(0, TotalChkH, TotalChkM, 00, 000);
                //int TotalMiniutes = Convert.ToInt32(New.TotalMinutes);
                //New = new TimeSpan(0, Convert.ToInt16(TGH1), Convert.ToInt16(TGM1), 00, 000);
                //TotalMiniutes += Convert.ToInt32(New.TotalMinutes);
                //gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value = TimeSpan.FromMinutes(TotalMiniutes);

                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = ds1.Tables[0].Rows[i]["AttendanceStatus"];

                if (DT.Rows.Count > 0)
                {
                    {
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "WO";
                    }

                }

                if (DT1.Rows.Count > 0)
                {
                    {
                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "HO";
                    }
                }

                if (Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "00:00:00" || Convert.ToString(ds1.Tables[0].Rows[i]["LessThen8Hrs"]) == "")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[11].Value = "";
                }
                else
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[11].Value = ds1.Tables[0].Rows[i]["LessThen8Hrs"].ToString().Substring(0, 5);
                }

                if ((ds1.Tables[0].Rows[i]["InTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["OutTime"].ToString() == "") && (ds1.Tables[0].Rows[i]["WorkingHrs"].ToString() == ""))
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[8].Value = "User";

                }
                else
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[8].Value = "System";
                }
                //manual Attendance entry
                if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "1st Half")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "FN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "2nd Half")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "AN";
                }
                else if (Convert.ToString(ds1.Tables[0].Rows[i]["NoonType"]) == "Full Time")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "Full Time";
                }
                else
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = ds1.Tables[0].Rows[i]["WorkedHalfTime"];
                }

                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[13].Value = ds1.Tables[0].Rows[i]["Lessthen8HrsTime"];

                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) == "Present")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.BackColor = Color.LightGreen;
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.SelectionBackColor = Color.LightGreen;
                    if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value) == "Full Time")
                    {
                        TotalPresent++;
                    }
                    else
                    {
                        TotalHalfDay++;
                    }
                }
                else
                {
                    TotalAbsent++;
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.BackColor = Color.White;
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Style.SelectionBackColor = Color.White;
                }
                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 1].Cells[11].Value) != "")
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].DefaultCellStyle.BackColor = Color.White;
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].DefaultCellStyle.SelectionBackColor = Color.White;
                }
                DateTime dt;
                dt = Convert.ToDateTime(TxtDate.Text);
                int d = (int)dt.DayOfWeek;
                if (d == 0 && DT1.Rows.Count != 0)
                {
                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "WO";
                }

                ////DataTable dt1 = new DataTable();
                ////dt1 = BlayerObj.SelectAttendance(TxtDate.Text, "Attendances", "", TxtLocationCode.Text);

                //#region Tmp Att
                //DataTable dtemp = new DataTable();
                //dtemp = BL.SelectAttendance1(TxtDate.Text, Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value), "", "", "", "EmpCode");
                //if (dtemp.Rows.Count > 0)
                //{
                //    string empcode = dtemp.Rows[0]["EmployeeCode"].ToString();
                //    if (empcode == Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value))
                //    {
                //        for (int K = 0; K < dt1.Rows.Count; K++)
                //        {
                //            if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value) == Convert.ToString(dt1.Rows[K]["EmployeeCode"]))
                //            {

                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value = dt1.Rows[K]["EmployeeCode"].ToString();
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value));
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value = "";
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[3].Value = "";
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value = "";
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = "";
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = "";

                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = dt1.Rows[K]["WorkedTime"].ToString();
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[11].Value = "";
                //                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[13].Value = "";

                //                string ifhalf = Convert.ToString(dt1.Rows[K]["Ifhalfday"]);
                //                if (ifhalf == "")
                //                {
                //                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value = "";
                //                }
                //                else
                //                {
                //                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value = dt1.Rows[K]["Ifhalfday"].ToString();
                //                    if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value) == "SL" || Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value) == "CL" || Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value) == "EL")
                //                    {
                //                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "Present";
                //                    }
                //                    else
                //                    {
                //                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = dt1.Rows[K]["TypeOfLeave"].ToString();
                //                    }
                //                }
  
                //            }
                //        }
                //    }
                //}
                //#endregion

                #region Late minute calculation

                decimal LatePeriod = 0;
                DTCount = BL.SelectRuleEngine("SelectCount", "");
                if (DTCount.Rows.Count > 0)
                {
                    LatePeriod = Convert.ToDecimal(DTCount.Rows[0]["LatePeriod"]);
                }
                DataTable DTCount1 = new DataTable();
                DataTable DTCount2 = new DataTable();
                DTCount = BL.SelectAttendance(TxtDate.Text, "SelectEmployee", "", "");
                LateCount = BL.SelectAttendance(TxtDate.Text, "SelectLateCount", "", "");
                    if (DTCount.Rows.Count > 0)
                    {
                        var Results1 = from row in DTCount.AsEnumerable()
                                       where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value)))
                                       select row;
                        var Results2 = from row in LateCount.AsEnumerable()
                                       where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[0].Value)))
                                       select row;
                        if (Results1.Any())
                        {
                            DTCount1 = Results1.CopyToDataTable();
                        }
                        if (DTCount1.Rows.Count > 0)
                        {
                            int DHours, Dminute, GHours, Gminute = 0;
                            int Minutes = 0;
                            string GH, GM;
                            DateTime original, updated;

                            GH = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value);
                            GM = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value);
                            if (GH == "")
                            {
                                GH = "00";
                            }
                            if (GM == "")
                            {
                                GM = "00:00";
                            }
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["TotalWorkingTime"]).Minute);
                            GHours = Convert.ToInt32((GH).ToString().Substring(0, 2));
                            if (GHours >= 0)
                            {
                                Gminute = Convert.ToInt32((GM).ToString().Substring(3, 2));
                            }
                            else
                            {
                                GHours = Convert.ToInt32((GH).ToString().Substring(1, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(4, 2));
                            }

                            /*************Half time claculation********/
                            TimeSpan interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                            Minutes = Convert.ToInt32(interval.TotalMinutes);
                            if (Minutes > PresentHours)
                            {
                                //if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) != "HO")
                                //{
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "Present";
                                //}
                            }
                            else
                            {
                                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) != "WO" && Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) != "HO")
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value = "Absent";
                                }
                            }

                            if (Minutes >= Workedhalftime)
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "Full Time";
                            }
                            else
                            {
                                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[9].Value) == "Present")
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "Half Time";
                                    if (gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value.ToString() == "Half Time")
                                    {
                                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value = "Absent";
                                    }
                                }
                                else
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[10].Value = "Full Time";
                                }
                            }
                            /*************End Half time claculation********/
                            DataTable DT5 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");

                            if (DT5.Rows.Count > 0)
                            {
                                interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                                Minutes = Convert.ToInt32(interval.TotalMinutes);
                            }
                            else
                            {
                                interval = new TimeSpan(0, GHours, Gminute, 00, 000);
                                original = new DateTime(2015, 4, 1, 0, 0, 0);
                                original = original.Add(interval);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                                Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                            }


                            //subtract lunch hours
                            if (DT1.Rows.Count > 0)
                            {
                                if (LeaveOtLunchDed == 1)
                                {
                                    DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                                    Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                                    Minutes -= (DHours * 60) + Dminute;
                                }
                            }
                            else
                            {
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["LunchTotalTime"]).Minute);
                                Minutes -= (DHours * 60) + Dminute;

                                if (OTStartTimeRadius > 0)
                                {
                                    int Minutes1 = 0;
                                    GH = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                                    GM = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                                    if (GH == "")
                                    {
                                        GH = "00";
                                    }
                                    if (GM == "")
                                    {
                                        GM = "00:00";
                                    }
                                    DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                    Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                    GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                    Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                    original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                    updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                                    Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);

                                    if (OTStartTime > 0)
                                    {
                                        DateTime OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                        OtStartradius = OtStartradius.AddMinutes(120);
                                        int NewOtStartMinutes = Convert.ToInt32(updated.Subtract(OtStartradius).TotalMinutes);
                                        OtStartradius = new DateTime(2015, 4, 1, 0, 0, 0);
                                        OtStartradius = OtStartradius.AddMinutes(NewOtStartMinutes);
                                        NewOtStartMinutes = Convert.ToInt32(original.Subtract(OtStartradius).TotalMinutes);

                                        if (NewOtStartMinutes < 0)
                                        {
                                            Minutes1 += NewOtStartMinutes;
                                        }
                                    }

                                    if (Minutes1 < 0)
                                    {
                                        Minutes1 = -Minutes1;
                                        if (Minutes1 < OTStartTimeRadius)
                                        {
                                            Minutes += -Minutes1;
                                        }
                                    }
                                }
                            }
                            if (StartTimeOT == 1)
                            {
                                int Minutes1 = 0;
                                GH = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                                GM = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                                if (GH == "")
                                {
                                    GH = "00";
                                }
                                if (GM == "")
                                {
                                    GM = "00:00";
                                }
                                DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                                Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                                GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                                Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                                original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                                updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                                Minutes1 = Convert.ToInt32(original.Subtract(updated).TotalMinutes);
                                if (Minutes1 < 0)
                                {
                                    Minutes += Minutes1;
                                }
                            }

                            if (Minutes > 0)
                            {
                                if (RoundOT == 1)
                                {
                                    TimeSpan ts = TimeSpan.FromMinutes(Minutes);
                                    int min = 0;
                                    var hours = (int)ts.TotalHours;
                                    min = ts.Minutes;
                                    //if (min > 0 && min <= 15)
                                    //{
                                    //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                    //}
                                    //else if (min > 15 && min <= 45)
                                    //{
                                    //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 30, 00);
                                    //}
                                    //else if (min > 45 && min <= 59)
                                    //{
                                    //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours + 1, 00, 00);
                                    //}
                                    //else
                                    //{
                                    //    gvAttendance.Rows[count].Cells[14].Value = new TimeSpan(ts.Hours, 00, 00);
                                    //}
                                    if (min > 0 && min <= 29)
                                    {
                                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                    }
                                    else if (min >= 30 && min <= 59)
                                    {
                                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 30) + ":00";
                                    }
                                    else
                                    {
                                        gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", 0) + ":00";
                                    }
                                }
                                else
                                {
                                    TimeSpan result = TimeSpan.FromMinutes(Minutes);
                                    var hours = (int)result.TotalHours;
                                    var minutes = result.Minutes;
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = string.Format("{0:D2}", hours) + ":" + string.Format("{0:D2}", minutes) + ":00";

                                   /// gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = TimeSpan.FromMinutes(Minutes);
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[14].Value = "00:00:00";
                            }
                            GH = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                            GM = Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[2].Value);
                            if (GH == "")
                            {
                                GH = "00";
                            }
                            if (GM == "")
                            {
                                GM = "00:00";
                            }
                            DHours = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Hour);
                            Dminute = Convert.ToInt32(Convert.ToDateTime(DTCount1.Rows[0]["StartTime"]).Minute);
                            GHours = Convert.ToInt32((GH).ToString().Substring(11, 2));
                            Gminute = Convert.ToInt32((GM).ToString().Substring(14, 2));
                            original = new DateTime(2015, 4, 1, GHours, Gminute, 0);
                            updated = new DateTime(2015, 4, 1, DHours, Dminute, 0);
                            Minutes = Convert.ToInt32(original.Subtract(updated).TotalMinutes);

                            if (Minutes >= LatePeriod)
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = Minutes;
                            }
                            else
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = 0;
                            }
                        }
                        else
                        {
                            gvAttendance.Rows[gvAttendance.Rows.Count - 1].Cells[6].Value = 0;
                        }

                        if (Results2.Any())
                        {
                            DTCount2 = Results2.CopyToDataTable();
                        }

                        if (DTCount2.Rows.Count > 0)
                        {
                            if (Convert.ToDouble(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value) > 0)
                            {
                                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value) != "00:00:00")
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 1 + Convert.ToInt32(DTCount2.Rows[0]["latecount"]);
                                }
                                else
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = 0;
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 0;
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 0;
                            }
                        }
                        else
                        {
                            if (Convert.ToDouble(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value) > 0)
                            {
                                if (Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[12].Value) == "" && Convert.ToString(gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[4].Value) != "00:00:00")
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 1;
                                }
                                else
                                {
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[6].Value = 0;
                                    gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 0;
                                }
                            }
                            else
                            {
                                gvAttendance.Rows[gvAttendance.Rows.Count - 2].Cells[5].Value = 0;
                            }
                        }
                        DTCount1.Rows.Clear();
                    }

                #endregion


            }

           
        }

        private void gvAttendance_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {

        }

        private void dpkAttendanceDate_Enter(object sender, EventArgs e)
        {
            
        }

        private void CmbEmpType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbEmpType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void gvAttendance_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (TxtDate.Text != string.Empty)
            {
                if (gvAttendance.CurrentCell.ColumnIndex == 9)
                {
                    DataTable Leave = new DataTable();
                    Leave = BL.SelectAttendance(TxtDate.Text, "BEFOREORAFTERWO", "", "");

                    string Flag = "";
                    Flag = SW.SWGet_Name("ShortName", "Tbl_LeaveSetting", "ShortName", Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value));
                    if (Flag == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value))
                    {
                        double LeaveOpening = 0.00;
                        DataTable Found1 = new DataTable();
                        var Results1 = from row in DtLeaveopening.AsEnumerable()
                                       where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)) && (row.Field<string>("LeaveType") == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value)))
                                       select row;
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            LeaveOpening = Convert.ToDouble(Found1.Rows[0]["LeaveDays"]);
                        }
                        else
                        {
                            LeaveOpening = 0;
                        }

                        if (StrAction == "Update")
                        {
                            DataTable Found2 = new DataTable();
                            var Results2 = from row in DtLeaveDay.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)) && (row.Field<string>("AttendanceStatus") == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value)))
                                           select row;
                            if (Results2.Any())
                            {
                                Found2 = Results2.CopyToDataTable();
                            }
                            if (Found2.Rows.Count > 0)
                            {
                                LeaveOpening = LeaveOpening + Convert.ToDouble(Found2.Rows[0]["LeaveDays"]);
                            }
                        }

                        if (LeaveOpening <= 0)
                        {
                            MessageBox.Show("Available Leave Balance is : 0", SW.strCompanyName);
                            gvAttendance.CurrentRow.Cells[9].Value = "Absent";
                        }
                    }
                    if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) != "")
                    {
                        if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) != "Absent")
                        {
                            DataTable LeaveNew = new DataTable();
                            if (Leave.Rows.Count > 0)
                            {
                                var LeaveLinq = from row in Leave.AsEnumerable()
                                                where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                                                select row;
                                if (LeaveLinq.Any())
                                {
                                    LeaveNew = LeaveLinq.CopyToDataTable();
                                }
                                if (LeaveNew.Rows.Count > 0)
                                {
                                    if (MessageBox.Show("" + LeaveNew.Rows[0]["AttendanceStatus"].ToString() + " has been detected.do you want to change status?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        for (int inti = 0; inti < BeforeAfter.Rows.Count; inti++)
                                        {
                                            if (Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value) == Convert.ToString(BeforeAfter.Rows[inti]["EmployeeCode"]))
                                            {
                                                string AttendanceStatus = Convert.ToString(BeforeAfter.Rows[inti]["AttendanceStatus"]);
                                                string AttendanceDate = Convert.ToString(BeforeAfter.Rows[inti]["AttendanceDate"]);
                                                string DedutionDate = Convert.ToString(BeforeAfter.Rows[inti]["DedutionDate"]);
                                                string EmployeeCode = Convert.ToString(BeforeAfter.Rows[inti]["EmployeeCode"]);
                                                string ConditionalStatus = Convert.ToString(BeforeAfter.Rows[inti]["ConditionalStatus"]);
                                                DRow = BeforeAfter.NewRow();
                                                DRow["AttendanceDate"] = AttendanceDate;
                                                DRow["DedutionDate"] = DedutionDate;
                                                DRow["EmployeeCode"] = EmployeeCode;
                                                DRow["AttendanceStatus"] = AttendanceStatus;
                                                DRow["ConditionalStatus"] = ConditionalStatus;
                                                DRow["ModifiedStatus"] = Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value);
                                                BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                                                BeforeAfter.Rows.Add(DRow);
                                            }
                                        }
                                        //BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                                    }
                                    else
                                    {
                                        gvAttendance.CurrentRow.Cells[9].Value = "Absent";
                                        return;
                                    }
                                }
                                LeaveNew.Rows.Clear();
                            }
                        }
                        else
                        {
                            DataTable LeaveNew = new DataTable();

                            if (Leave.Rows.Count > 0)
                            {
                                var LeaveLinq = from row in Leave.AsEnumerable()
                                                where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                                                select row;
                                if (LeaveLinq.Any())
                                {
                                    LeaveNew = LeaveLinq.CopyToDataTable();
                                }
                                if (LeaveNew.Rows.Count > 0)
                                {
                                    string Status = "";
                                    DataTable DT = BL.SelectAttendance(TxtDate.Text, "Saturday", "", "");
                                    if (DT.Rows.Count > 0)
                                    {
                                        Status = "WO";

                                    }
                                    DataTable DT1 = BL.SelectAttendance(TxtDate.Text, "Leave", "", "");
                                    if (DT.Rows.Count > 0)
                                    {
                                        Status = "HO";
                                    }
                                    DateTime dt;
                                    dt = Convert.ToDateTime(TxtDate.Text);
                                    int d = (int)dt.DayOfWeek;
                                    if (d == 0 && DT1.Rows.Count != 0)
                                    {
                                        Status = "WO";
                                    }
                                    BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                                    DRow = BeforeAfter.NewRow();
                                    DRow["AttendanceDate"] = Convert.ToDateTime(TxtDate.Text).AddDays(-1).ToString("dd/MM/yyyy");
                                    DRow["DedutionDate"] = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
                                    DRow["EmployeeCode"] = Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value);
                                    DRow["AttendanceStatus"] = Status;
                                    DRow["ConditionalStatus"] = "Absent";
                                    DRow["ModifiedStatus"] = "";
                                    BeforeAfter.Rows.Add(DRow);
                                }
                            }
                        }
                    }
                    if ("Present" != Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) && "OD" != Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) && "CO" != Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) && "HO" != Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) && "WO" != Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value))
                    {
                        if (Leave.Rows.Count == 0)
                        {
                            DataTable Leave1 = new DataTable();
                            Leave1 = BL.SelectAttendance(TxtDate.Text, "BEFOREAFTER", Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value), Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value));
                            BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                            if (Leave1.Rows.Count > 0)
                            {
                                for (int i = 0; i < Leave1.Rows.Count; i++)
                                {
                                    DRow = BeforeAfter.NewRow();
                                    DRow["AttendanceDate"] = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
                                    DRow["DedutionDate"] = Convert.ToDateTime(Leave1.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                                    DRow["EmployeeCode"] = Convert.ToString(Leave1.Rows[i]["EmployeeCode"]);
                                    DRow["AttendanceStatus"] = Convert.ToString(Leave1.Rows[i]["AttendanceStatus"]);
                                    DRow["ConditionalStatus"] = "Absent";
                                    DRow["ModifiedStatus"] = "";
                                    BeforeAfter.Rows.Add(DRow);
                                }
                                MessageBox.Show("Leave Deducted", SW.strCompanyName);
                            }
                        }
                    }
                    if ("Present" == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) || "OD" == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) || "CO" == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) || "HO" == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) || "WO" == Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value))
                    {
                        if (Leave.Rows.Count > 0)
                        {
                            var LeaveLinq = from row in Leave.AsEnumerable()
                                            where ((row.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)))
                                            select row;
                            if (LeaveLinq.Any())
                            {

                            }
                            else
                            {
                                BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                            }
                        }
                        else
                        {
                            BeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                        }
                    }
                    if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) != "Absent" && Leave.Rows.Count == 0)
                    {
                        DataTable Leave1 = new DataTable();
                        Leave1 = BL.SelectAttendance(TxtDate.Text, "DETECTIONBEFOREAFTER", Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value), Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value));
                        if (Leave1.Rows.Count > 0)
                        {
                            if (MessageBox.Show("Do you want to change status?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                //for (int i = 0; i < Leave1.Rows.Count; i++)
                                //{
                                //    DRow = DetectionBeforeAfter.NewRow();
                                //    DRow["AttendanceDate"] = Convert.ToDateTime(Leave1.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                                //    DRow["DedutionDate"] = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
                                //    DRow["EmployeeCode"] = Convert.ToString(Leave1.Rows[i]["EmployeeCode"]);
                                //    DRow["AttendanceStatus"] = Convert.ToString(Leave1.Rows[i]["AttendanceStatus"]);
                                //    DRow["ConditionalStatus"] = Convert.ToString(Leave1.Rows[i]["ConditionalStatus"]);
                                //    DRow["ModifiedStatus"] = Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value);
                                //    DetectionBeforeAfter.Rows.Add(DRow);
                                //}
                            }
                            else
                            {
                                gvAttendance.CurrentRow.Cells[9].Value = "Absent";
                            }
                        }
                    }
                    else if (Convert.ToString(gvAttendance.CurrentRow.Cells[9].Value) == "Absent" && Leave.Rows.Count == 0)
                    {
                        DetectionBeforeAfter.AsEnumerable().Where(r => r.Field<string>("EmployeeCode") == Convert.ToString(gvAttendance.CurrentRow.Cells[0].Value)).ToList().ForEach(row => row.Delete());
                    }
                }
            }
        }

        private void TimeCalculation()
        {

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void CmbSEmpType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbSEmpType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrpRotation.Visible = false;
            gvAttendance.Visible = true;
            GrpDetails.Visible = false;
            GrdRotationalShift.Rows.Count = 1;
            BtnProcess.Enabled = true;
        }

        private void BtnModify_Click(object sender, EventArgs e)
        {
            FrmInOutDetails InOutDetails = new FrmInOutDetails();
            InOutDetails.call(label5.Text, label2.Text, TxtDate.Text);
            InOutDetails.ShowDialog();
        }

        private void GrpDetails_Enter(object sender, EventArgs e)
        {

        }
        private void GrdSAttendance_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSAttendance.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSAttendance.CurrentCell.ColumnIndex == 3)
                    {
                        BeforeAfter.Rows.Clear();
                        DetectionBeforeAfter.Rows.Clear();
                        FrmAttendance_Activated("", e);
                        SW.SetFunctionalrights("HR", "Attendance");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtDate.Enabled = false;
                        TxtDate.Text = Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy");
                        DataTable SelectDtData = new DataTable();
                        SelectDtData = BL.SelectAttendance(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy"), "SelectBeforeAfter", CmbSEmpType.Text, Convert.ToString(GrdSAttendance.CurrentRow.Cells[0].Value));
                        BeforeAfter.Rows.Clear();
                        for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        {
                            DRow = BeforeAfter.NewRow();
                            DRow["AttendanceDate"] = Convert.ToDateTime(SelectDtData.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                            DRow["DedutionDate"] = Convert.ToDateTime(SelectDtData.Rows[i]["DedutionDate"]).ToString("dd/MM/yyyy");
                            DRow["EmployeeCode"] = Convert.ToString(SelectDtData.Rows[i]["EmployeeCode"]);
                            DRow["AttendanceStatus"] = Convert.ToString(SelectDtData.Rows[i]["AttendanceStatus"]);
                            DRow["ConditionalStatus"] = Convert.ToString(SelectDtData.Rows[i]["ConditionalStatus"]);
                            DRow["ModifiedStatus"] = Convert.ToString(SelectDtData.Rows[i]["ModifiedStatus"]);
                            BeforeAfter.Rows.Add(DRow);
                        }
                        if (CmbSEmpType.Text != "")
                        {
                            DisplayDtTable1(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy"), "Select1", CmbSEmpType.Text, GrdSAttendance.CurrentRow.Cells[0].Value.ToString());
                        }
                        else
                        {
                            DisplayDtTable(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy"), "Select1", CmbSEmpType.Text, GrdSAttendance.CurrentRow.Cells[0].Value.ToString());

                        }
                        string RoundOtstr = Convert.ToString(SW.SWGet_Name("RoundOT", "RuleEngineHd", "RoundOT", "1"));
                        if (RoundOtstr == "1")
                        {
                            RoundOT = 1;
                        }
                        else
                        {
                            RoundOT = 0;
                        }
                        string StratTimeotstr = Convert.ToString(SW.SWGet_Name("OtStartTime", "RuleEngineHd", "StartTimeOT", "1"));
                        if (StratTimeotstr == "1")
                        {
                            StartTimeOT = 1;
                        }
                        else
                        {
                            StartTimeOT = 0;
                        }
                        string WorkedHalfTimestr = Convert.ToString(SW.SWGet_Name("WorkHalfTime", "RuleEngineHd", "1", "1"));
                        if (WorkedHalfTimestr != "")
                        {
                            Workedhalftime = Convert.ToInt16(WorkedHalfTimestr);
                        }
                        string PresentHoursStr = Convert.ToString(SW.SWGet_Name("PersentHours", "RuleEngineHd", "1", "1"));
                        if (PresentHoursStr != "")
                        {
                            PresentHours = Convert.ToInt16(PresentHoursStr);
                        }

                        string LeaveOtLunchDedStr = Convert.ToString(SW.SWGet_Name("LeaveOtLunchDedution", "RuleEngineHd", "1", "1"));
                        if (LeaveOtLunchDedStr != "")
                        {
                            LeaveOtLunchDed = Convert.ToInt16(LeaveOtLunchDedStr);
                        }
                        string OTStartTimeRadiusStr = Convert.ToString(SW.SWGet_Name("OtStartTime", "RuleEngineHd", "1", "1"));
                        if (OTStartTimeRadiusStr != "")
                        {
                            OTStartTimeRadius = Convert.ToInt16(OTStartTimeRadiusStr);
                        }

                        DtLeaveopening = BL.SelectAttendance(TxtDate.Text, "LeaveCalNow", "", "");
                        DtLeaveDay = BL.SelectAttendance(TxtDate.Text, "LeaveDeductionDay", "", "");
                        dpkAttendanceDate.Enabled = false;
                        TbCtrlAttendance.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdSAttendance.CurrentCell.ColumnIndex == 4)
                    {
                        DateTime a = Convert.ToDateTime(Convert.ToString(GrdSAttendance.CurrentRow.Cells[2].Value)).AddDays(1);
                        if (Convert.ToString(SW.SWGet_NameThree("AttendanceDate", "Tbl_Attendance", "AttendanceDate", a.ToString("yyyy-MM-dd"), "EmployeeType", CmbSEmpType.Text, "LocationCode", Convert.ToString(GrdSAttendance.CurrentRow.Cells[0].Value))) != "")
                        {
                            MessageBox.Show("Next day attendance already processed,don't delete.", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            //return;
                        }

                        FrmAttendance_Activated("", e);
                        SW.SetFunctionalrights("HR", "Attendance");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BlayerObj.SelectAttendance(Convert.ToDateTime(GrdSAttendance.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy"), "Delete", CmbSEmpType.Text, GrdSAttendance.CurrentRow.Cells[0].Value.ToString());
                            StrDeleteErrorResult = BlayerObj.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                TxtDate.Clear();
                                TxtTotalPresent.Clear();
                                TxtTotalAbsent.Clear();
                                TxtTotalHafDay.Clear();
                                gvAttendance.Rows.Clear();
                                gvDetials.Rows.Clear();
                                TxtLocationCode.Clear();
                                TxtLocationName.Clear();
                                CmbEmpType.Text = "Company";
                                dpkAttendanceDate.Enabled = true;
                                SW.SetFunctionalrights("HR", "Attendance");
                                StrAction = "Save";
                                BtnProcess.Enabled = true;
                                SW.SWFormButtonStatus(this, "Save");
                                BeforeAfter.Rows.Clear();
                                DetectionBeforeAfter.Rows.Clear();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FlexEditAtten_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlexEditAtten.Row;
                if (selectedRow >= 1)
                 {
                   if (FlexEditAtten.MouseRow > 0)
                     {
                    //int selectedRow = FlexEditAtten.Row;
                    //if (selectedRow >= 1)
                    //{
                        if (Convert.ToString(FlexEditAtten[selectedRow, 1]) != "")
                        {
                            if (FlexEditAtten.ColSel == 4)
                            {
                                BeforeAfter.Rows.Clear();
                                DetectionBeforeAfter.Rows.Clear();
                                FrmAttendance_Activated("", e);
                                SW.SetFunctionalrights("HR", "Attendance");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                TxtDate.Enabled = false;
                                TxtDate.Text = Convert.ToDateTime(FlexEditAtten[FlexEditAtten.Row, 3]).ToString("dd/MM/yyyy");
                               
                                DataTable SelectDtData = new DataTable();
                                SelectDtData = BL.SelectAttendance(Convert.ToDateTime(FlexEditAtten[FlexEditAtten.Row, 3]).ToString("dd/MM/yyyy"), "SelectBeforeAfter", CmbSEmpType.Text, Convert.ToString(FlexEditAtten[FlexEditAtten.Row, 1]));
                                BeforeAfter.Rows.Clear();
                                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                                {
                                    DRow = BeforeAfter.NewRow();
                                    DRow["AttendanceDate"] = Convert.ToDateTime(SelectDtData.Rows[i]["AttendanceDate"]).ToString("dd/MM/yyyy");
                                    DRow["DedutionDate"] = Convert.ToDateTime(SelectDtData.Rows[i]["DedutionDate"]).ToString("dd/MM/yyyy");
                                    DRow["EmployeeCode"] = Convert.ToString(SelectDtData.Rows[i]["EmployeeCode"]);
                                    DRow["AttendanceStatus"] = Convert.ToString(SelectDtData.Rows[i]["AttendanceStatus"]);
                                    DRow["ConditionalStatus"] = Convert.ToString(SelectDtData.Rows[i]["ConditionalStatus"]);
                                    DRow["ModifiedStatus"] = Convert.ToString(SelectDtData.Rows[i]["ModifiedStatus"]);
                                    BeforeAfter.Rows.Add(DRow);
                                }
                                if (CmbSEmpType.Text != "")
                                {
                                    DisplayDtTable1(Convert.ToDateTime(FlexEditAtten[FlexEditAtten.Row, 3]).ToString("dd/MM/yyyy"), "Select1", CmbSEmpType.Text,Convert.ToString(FlexEditAtten[FlexEditAtten.Row, 1]));
                                }
                                else
                                {
                                    DisplayDtTable(Convert.ToDateTime(FlexEditAtten[FlexEditAtten.Row, 3]).ToString("dd/MM/yyyy"), "Select1", CmbSEmpType.Text,Convert.ToString( FlexEditAtten[FlexEditAtten.Row, 1]));

                                }
                                string RoundOtstr = Convert.ToString(SW.SWGet_Name("RoundOT", "RuleEngineHd", "RoundOT", "1"));
                                if (RoundOtstr == "1")
                                {
                                    RoundOT = 1;
                                }
                                else
                                {
                                    RoundOT = 0;
                                }
                                string StratTimeotstr = Convert.ToString(SW.SWGet_Name("OtStartTime", "RuleEngineHd", "StartTimeOT", "1"));
                                if (StratTimeotstr == "1")
                                {
                                    StartTimeOT = 1;
                                }
                                else
                                {
                                    StartTimeOT = 0;
                                }
                                string WorkedHalfTimestr = Convert.ToString(SW.SWGet_Name("WorkHalfTime", "RuleEngineHd", "1", "1"));
                                if (WorkedHalfTimestr != "")
                                {
                                    Workedhalftime = Convert.ToInt16(WorkedHalfTimestr);
                                }
                                string PresentHoursStr = Convert.ToString(SW.SWGet_Name("PersentHours", "RuleEngineHd", "1", "1"));
                                if (PresentHoursStr != "")
                                {
                                    PresentHours = Convert.ToInt16(PresentHoursStr);
                                }

                                string LeaveOtLunchDedStr = Convert.ToString(SW.SWGet_Name("LeaveOtLunchDedution", "RuleEngineHd", "1", "1"));
                                if (LeaveOtLunchDedStr != "")
                                {
                                    LeaveOtLunchDed = Convert.ToInt16(LeaveOtLunchDedStr);
                                }
                                string OTStartTimeRadiusStr = Convert.ToString(SW.SWGet_Name("OtStartTime", "RuleEngineHd", "1", "1"));
                                if (OTStartTimeRadiusStr != "")
                                {
                                    OTStartTimeRadius = Convert.ToInt16(OTStartTimeRadiusStr);
                                }
                                string OTStartTimeStr = Convert.ToString(SW.SWGet_Name("OtStartTimeRadius", "RuleEngineHd", "1", "1"));
                                if (OTStartTimeStr != "")
                                {
                                    OTStartTime = Convert.ToInt16(OTStartTimeStr);
                                }



                                DtLeaveopening = BL.SelectAttendance(TxtDate.Text, "LeaveCalNow", "", "");
                                DtLeaveDay = BL.SelectAttendance(TxtDate.Text, "LeaveDeductionDay", "", "");
                                dpkAttendanceDate.Enabled = false;
                                TbCtrlAttendance.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");

                            }
                            else if (FlexEditAtten.ColSel == 5)
                            {
                                DateTime a = Convert.ToDateTime(Convert.ToString(FlexEditAtten[FlexEditAtten.Row, 3])).AddDays(1);
                                if (Convert.ToString(SW.SWGet_NameThree("AttendanceDate", "Tbl_Attendance", "AttendanceDate", a.ToString("yyyy-MM-dd"), "EmployeeType", CmbSEmpType.Text, "LocationCode", Convert.ToString(FlexEditAtten[FlexEditAtten.Row, 1]))) != "")
                                {
                                    MessageBox.Show("Next day attendance already processed,don't delete.", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    //return;
                                }

                                FrmAttendance_Activated("", e);
                                SW.SetFunctionalrights("HR", "Attendance");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allowed", CompanyName);
                                    return;
                                }
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BlayerObj.SelectAttendance(Convert.ToDateTime(FlexEditAtten[FlexEditAtten.Row, 3]).ToString("dd/MM/yyyy"), "Delete", CmbSEmpType.Text,Convert.ToString(FlexEditAtten[FlexEditAtten.Row, 1]));
                                    StrDeleteErrorResult = BlayerObj.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        TxtDate.Clear();
                                        TxtTotalPresent.Clear();
                                        TxtTotalAbsent.Clear();
                                        TxtTotalHafDay.Clear();
                                        gvAttendance.Rows.Clear();
                                        gvDetials.Rows.Clear();
                                        TxtLocationCode.Clear();
                                        TxtLocationName.Clear();
                                        CmbEmpType.Text = "Company";
                                        dpkAttendanceDate.Enabled = true;
                                        SW.SetFunctionalrights("HR", "Attendance");
                                        StrAction = "Save";
                                        BtnProcess.Enabled = true;
                                        SW.SWFormButtonStatus(this, "Save");
                                        BeforeAfter.Rows.Clear();
                                        DetectionBeforeAfter.Rows.Clear();
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    FillGrid();
                                }
                            }
                        }
                    }
                }
            }


            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
     }
    
}
        