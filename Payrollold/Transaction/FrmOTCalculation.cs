using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmOTCalculation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BlayerObj = new Blayer();
        DataTable DtDetail = new DataTable();
        String StrAction, StrErrorResult;
        int TmpData = 0;
        public FrmOTCalculation()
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

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void FrmOTConfirmation_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("HR", "OT Calculation");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmOTConfirmation_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void FrmOTConfirmation_Load(object sender, EventArgs e)
        {
            DateTime a;
            SW.SetFunctionalrights("HR", "OT Calculation");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            dpkFromDate.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            a = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            dPkTodate.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            dpkFromDate.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            dPkTodate.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);

         
        }
       
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where b.LocationCode=a.WorkingLocation", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "FromDate":
                        SW.SWComSearch("select distinct FromDate,ToDate from OTCalculationHD", "FromDate", "FromDate", "ToDate", this, "where", "From Date", "To Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "FromDate":
                        TxtsFromDate.Text = Convert.ToDateTime(FrmView.listvar).ToString("dd/MM/yyyy");
                        TxtSToDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void OTHRSCHANGES()
        {
            this.FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Select the location", SW.strCompanyName);
                return;
            }
            if (TxtFromDate.Text == "")
            {
                MessageBox.Show("Select the From Date", SW.strCompanyName);
                return;
            }
            if (TxtToDate.Text == "")
            {
                MessageBox.Show("Select the To Date", SW.strCompanyName);
                return;
            }

            DateTime d1 = Convert.ToDateTime(TxtToDate.Text);
            DateTime d2 = Convert.ToDateTime(TxtFromDate.Text);
            double Totaldays = (d1 - d2).TotalDays;

            if (Totaldays >= 31)
            {
                MessageBox.Show("Maximum 31 days allowed", SW.strCompanyName);
                return;
            }
            DataTable dt = new DataTable();
            dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "CheckRepeat");
            if (Convert.ToInt32(dt.Rows[0]["CheckRepeat"]) > 0)
            {
                MessageBox.Show("This between dates already Processed!!!", SW.strCompanyName);
                return;
            }


            FlxGrdSalaryProcess.Rows.Fixed = 2;
            FlxGrdSalaryProcess.Rows.Count = 2;
            FlxGrdSalaryProcess.AllowMerging = AllowMergingEnum.FixedOnly;
            FlxGrdSalaryProcess.AllowDragging = AllowDraggingEnum.Both;
            FlxGrdSalaryProcess.AllowFreezing = AllowFreezingEnum.Both;

            dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "BetweenDates");
            TmpData = dt.Rows.Count;
            FlxGrdSalaryProcess.Cols.Count = 6 + 8 + dt.Rows.Count * 3;

            for (int count = 0; count < 6 + 3 + dt.Rows.Count * 3; count++)
            {
                FlxGrdSalaryProcess.Cols[count].AllowEditing = false;
            }
            FlxGrdSalaryProcess.Cols[3].Visible = false;
            if (dt.Rows.Count > 0)
            {
                FlxGrdSalaryProcess[0, 0] = "SL NO";
                FlxGrdSalaryProcess[1, 0] = "SL NO";
                FlxGrdSalaryProcess[0, 1] = "Employee Code";
                FlxGrdSalaryProcess[1, 1] = "Employee Code";
                FlxGrdSalaryProcess[0, 2] = "Employee Name";
                FlxGrdSalaryProcess[1, 2] = "Employee Name";
                FlxGrdSalaryProcess[0, 3] = "Basic";
                FlxGrdSalaryProcess[1, 3] = "Basic";
                FlxGrdSalaryProcess[0, 4] = "First OT Amount";
                FlxGrdSalaryProcess[1, 4] = "First OT Amount";
                FlxGrdSalaryProcess[0, 5] = "Second OT Amount";
                FlxGrdSalaryProcess[1, 5] = "Second OT Amount";

                int TmpCount = 0;
                for (int count = 0; count < dt.Rows.Count; count++)
                {
                    FlxGrdSalaryProcess[0, TmpCount + 6] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[0, TmpCount + 7] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[0, TmpCount + 8] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[1, TmpCount + 6] = "OT Hours";
                    FlxGrdSalaryProcess[1, TmpCount + 7] = "OT Amount";
                    FlxGrdSalaryProcess[1, TmpCount + 8] = "OT Tiffen";
                    FlxGrdSalaryProcess.Cols[TmpCount + 8].Visible = false;
                    TmpCount += 3;
                }
                FlxGrdSalaryProcess[0, 6 + 0 + dt.Rows.Count * 3] = "HRS1";
                FlxGrdSalaryProcess[1, 6 + 0 + dt.Rows.Count * 3] = "HRS1";

                FlxGrdSalaryProcess[0, 6 + 1 + dt.Rows.Count * 3] = "HRS2";
                FlxGrdSalaryProcess[1, 6 + 1 + dt.Rows.Count * 3] = "HRS2";

                FlxGrdSalaryProcess[0, 6 + 2 + dt.Rows.Count * 3] = "Total HR";
                FlxGrdSalaryProcess[1, 6 + 2 + dt.Rows.Count * 3] = "Total HR";

                FlxGrdSalaryProcess[0, 6 + 3 + dt.Rows.Count * 3] = "Wage1";
                FlxGrdSalaryProcess[1, 6 + 3 + dt.Rows.Count * 3] = "Wage1";
                FlxGrdSalaryProcess[0, 6 + 4 + dt.Rows.Count * 3] = "Wage2";
                FlxGrdSalaryProcess[1, 6 + 4 + dt.Rows.Count * 3] = "Wage2";

                FlxGrdSalaryProcess[0, 6 + 5 + dt.Rows.Count * 3] = "Total Wages";
                FlxGrdSalaryProcess[1, 6 + 5 + dt.Rows.Count * 3] = "Total Wages";

                //FlxGrdSalaryProcess[0, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                //FlxGrdSalaryProcess[1, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                //FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess[0, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                //FlxGrdSalaryProcess[1, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                //FlxGrdSalaryProcess[0, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                //FlxGrdSalaryProcess[1, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                //FlxGrdSalaryProcess[0, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                //FlxGrdSalaryProcess[1, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                FlxGrdSalaryProcess[0, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                FlxGrdSalaryProcess[1, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                FlxGrdSalaryProcess[0, 6 + 7 + dt.Rows.Count * 3] = "Total";
                FlxGrdSalaryProcess[1, 6 + 7 + dt.Rows.Count * 3] = "Total";

                FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowEditing = true;
                FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowEditing = true;
                FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowEditing = false;
                FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowEditing = false;
                FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowEditing = false;

                FlxGrdSalaryProcess.Rows[0].AllowMerging = true;
                FlxGrdSalaryProcess.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxGrdSalaryProcess.Rows[1].AllowMerging = true;
                FlxGrdSalaryProcess.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxGrdSalaryProcess.Cols[0].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[1].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[2].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[4].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[5].AllowMerging = true;


                FlxGrdSalaryProcess.Cols[6 + 0 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 1 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowMerging = true;

                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();
                dt1 = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "Process");
                dt2 = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "Process1");
                DataTable Found1 = new DataTable();
                if (dt1.Rows.Count > 0)
                {
                    string Othours = "0";
                    string Othours1 = "0";
                    double TotalOT = 0.00, TotalTiffen = 0.00;
                    TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                    TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                    double TotalTimeHours = 0.00;
                    double TotalTimeMIN = 0.00;
                    double TmpTimeHours = 0.00;
                    double TmpTimeMin = 0.00;
                    for (int count = 0; count < dt1.Rows.Count; count++)
                    {

                        FlxGrdSalaryProcess.Rows.Add();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 1] = dt1.Rows[count]["EmployeeCode"].ToString();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 2] = dt1.Rows[count]["EmployeeName"].ToString();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 3] = 0.00;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 4] = dt1.Rows[count]["FirstAmount"];
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 5] = dt1.Rows[count]["SecondAmount"];
                        TmpCount = 0;
                        TotalTiffen = 0.00;
                        TotalOT = 0.00;
                        TotalTime = new TimeSpan(0, 0, 0);
                        TotalTimeHours = TotalTimeMIN = TmpTimeHours = TmpTimeMin = 0.00;
                        for (int count1 = 0; count1 < dt.Rows.Count; count1++)
                        {
                            var Results1 = from row in dt2.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == dt1.Rows[count]["EmployeeCode"].ToString()) && (row.Field<string>("AttendanceDate") == Convert.ToString(FlxGrdSalaryProcess[0, TmpCount + 6])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                if (Convert.ToString(Found1.Rows[0]["TOTHRS"]) != "")
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = Found1.Rows[0]["TOTHRS"];
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = Found1.Rows[0]["FoodAllowance"];
                                    TotalTiffen = TotalTiffen + Convert.ToDouble(Found1.Rows[0]["FoodAllowance"]);
                                    Othours = Convert.ToString(Found1.Rows[0]["TOTHRS"]).Substring(0, 2);
                                    Othours1 = Convert.ToString(Found1.Rows[0]["TOTHRS"]).Substring(3, 2);

                                    if (TxtFromDate.Text.Substring(3, 2) == TxtToDate.Text.Substring(3, 2))
                                    {
                                        if (Convert.ToDouble(Othours1) > 0)
                                        {
                                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                            TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                            TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                            TmpTimeHours = int.Parse(Othours);
                                            TmpTimeMin = int.Parse(Othours1);
                                            TotalTimeHours += TmpTimeHours;
                                            TotalTimeMIN += TmpTimeMin;
                                            TotalTime += TmpTime;
                                        }
                                        else
                                        {
                                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                            TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                            TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                            TmpTimeHours = int.Parse(Othours);
                                            TmpTimeMin = int.Parse(Othours1);
                                            TotalTimeHours += TmpTimeHours;
                                            TotalTimeMIN += TmpTimeMin;
                                            TotalTime += TmpTime;
                                        }
                                    }
                                    else if (TxtFromDate.Text.Substring(3, 2) != TxtToDate.Text.Substring(3, 2))
                                    {
                                        if (Convert.ToString(FlxGrdSalaryProcess[0, TmpCount + 6]).Substring(3, 2) == TxtFromDate.Text.Substring(3, 2))
                                        {
                                            if (Convert.ToDouble(Othours1) > 0)
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                            else
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                        }
                                        else
                                        {
                                            if (Convert.ToDouble(Othours1) > 0)
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["SecondAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                            else
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["SecondAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                        }
                                    }

                                }
                                else
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = "00:00:00";
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = 0;
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = "0.00";
                                }
                            }
                            else
                            {
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = "00:00:00";
                                //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = 0;
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = 0;
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = "0.00";
                            }
                            Othours1 = "0";
                            Othours = "0";
                            TmpCount += 3;
                            Found1.Rows.Clear();
                        }
                        double NewHours = (TotalTimeMIN - TotalTimeMIN % 60) / 60;
                        TotalTimeMIN = (TotalTimeMIN - NewHours * 60);
                        NewHours = NewHours + TotalTimeHours;
                        string Hours = "", TimeMIN = "";
                        if (NewHours < 10)
                        {
                            Hours = "0" + NewHours;
                        }
                        else
                        {
                            Hours = Convert.ToString(NewHours);
                        }
                        if (TotalTimeMIN < 10)
                        {
                            TimeMIN = "0" + TotalTimeMIN;
                        }
                        else
                        {
                            TimeMIN = Convert.ToString(TotalTimeMIN);
                        }


                        //  FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 0 + dt.Rows.Count * 3] = Hours + ":" + TimeMIN + ":" + "00";
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 0 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 2 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 1 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 2 + dt.Rows.Count * 3] = 0;

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 3 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 4 + dt.Rows.Count * 3] = 0;

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 5 + dt.Rows.Count * 3] = Math.Round(TotalOT, 0);

                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 1 + dt.Rows.Count * 3] = Math.Round(TotalOT, 0);
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 4 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 5 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3] = Math.Round(Math.Round((TotalOT), 0) * (1.75 / 100), 0);
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 7 + dt.Rows.Count * 3] = Math.Round((TotalOT), 0) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3]);

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3] = Math.Round(Math.Round((TotalOT), 0) * (1.75 / 100), 0);
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 7 + dt.Rows.Count * 3] = Math.Round((TotalOT), 0) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3]);
                    }
                }
                SWNOWRowHeaderNocomp(FlxGrdSalaryProcess);
                FlxGrdSalaryProcess.AutoSizeCols();
            }

        }

        private void OTHoURSNORMALPROCESS()
        {
             this.FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Select the location", SW.strCompanyName);
                return;
            }
            if (TxtFromDate.Text == "")
            {
                MessageBox.Show("Select the From Date", SW.strCompanyName);
                return;
            }
            if (TxtToDate.Text == "")
            {
                MessageBox.Show("Select the To Date", SW.strCompanyName);
                return;
            }

            DateTime d1 = Convert.ToDateTime(TxtToDate.Text);
            DateTime d2 = Convert.ToDateTime(TxtFromDate.Text);
            double Totaldays = (d1 - d2).TotalDays;

            if (Totaldays >= 31)
            {
                MessageBox.Show("Maximum 31 days allowed", SW.strCompanyName);
                return;
            }
            DataTable dt = new DataTable();
            dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "CheckRepeat");
            if (Convert.ToInt32(dt.Rows[0]["CheckRepeat"]) > 0)
            {
                MessageBox.Show("This between dates already Processed!!!", SW.strCompanyName);
                return;
            }


            FlxGrdSalaryProcess.Rows.Fixed = 2;
            FlxGrdSalaryProcess.Rows.Count = 2;
            FlxGrdSalaryProcess.AllowMerging = AllowMergingEnum.FixedOnly;
            FlxGrdSalaryProcess.AllowDragging = AllowDraggingEnum.Both;
            FlxGrdSalaryProcess.AllowFreezing = AllowFreezingEnum.Both;

            dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "BetweenDates");
            TmpData = dt.Rows.Count;
            FlxGrdSalaryProcess.Cols.Count = 6 + 8 + dt.Rows.Count * 3;

            for (int count = 0; count < 6 + 3 + dt.Rows.Count * 3; count++)
            {
                FlxGrdSalaryProcess.Cols[count].AllowEditing = false;
            }
            FlxGrdSalaryProcess.Cols[3].Visible = false;
            if (dt.Rows.Count > 0)
            {
                FlxGrdSalaryProcess[0, 0] = "SL NO";
                FlxGrdSalaryProcess[1, 0] = "SL NO";
                FlxGrdSalaryProcess[0, 1] = "Employee Code";
                FlxGrdSalaryProcess[1, 1] = "Employee Code";
                FlxGrdSalaryProcess[0, 2] = "Employee Name";
                FlxGrdSalaryProcess[1, 2] = "Employee Name";
                FlxGrdSalaryProcess[0, 3] = "Basic";
                FlxGrdSalaryProcess[1, 3] = "Basic";
                FlxGrdSalaryProcess[0, 4] = "First OT Amount";
                FlxGrdSalaryProcess[1, 4] = "First OT Amount";
                FlxGrdSalaryProcess[0, 5] = "Second OT Amount";
                FlxGrdSalaryProcess[1, 5] = "Second OT Amount";

                int TmpCount = 0;
                for (int count = 0; count < dt.Rows.Count; count++)
                {
                    FlxGrdSalaryProcess[0, TmpCount + 6] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[0, TmpCount + 7] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[0, TmpCount + 8] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                    FlxGrdSalaryProcess[1, TmpCount + 6] = "OT Hours";
                    FlxGrdSalaryProcess[1, TmpCount + 7] = "OT Amount";
                    FlxGrdSalaryProcess[1, TmpCount + 8] = "OT Tiffen";
                    FlxGrdSalaryProcess.Cols[TmpCount + 8].Visible = false;
                    TmpCount += 3;
                }
                FlxGrdSalaryProcess[0, 6 + 0 + dt.Rows.Count * 3] = "HRS1";
                FlxGrdSalaryProcess[1, 6 + 0 + dt.Rows.Count * 3] = "HRS1";

                FlxGrdSalaryProcess[0, 6 + 1 + dt.Rows.Count * 3] = "HRS2";
                FlxGrdSalaryProcess[1, 6 + 1 + dt.Rows.Count * 3] = "HRS2";

                FlxGrdSalaryProcess[0, 6 + 2 + dt.Rows.Count * 3] = "Total HR";
                FlxGrdSalaryProcess[1, 6 + 2 + dt.Rows.Count * 3] = "Total HR";

                FlxGrdSalaryProcess[0, 6 + 3 + dt.Rows.Count * 3] = "Wage1";
                FlxGrdSalaryProcess[1, 6 + 3 + dt.Rows.Count * 3] = "Wage1";
                FlxGrdSalaryProcess[0, 6 + 4 + dt.Rows.Count * 3] = "Wage2";
                FlxGrdSalaryProcess[1, 6 + 4 + dt.Rows.Count * 3] = "Wage2";

                FlxGrdSalaryProcess[0, 6 + 5 + dt.Rows.Count * 3] = "Total Wages";
                FlxGrdSalaryProcess[1, 6 + 5 + dt.Rows.Count * 3] = "Total Wages";

                //FlxGrdSalaryProcess[0, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                //FlxGrdSalaryProcess[1, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                //FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].Visible = false;
                //FlxGrdSalaryProcess[0, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                //FlxGrdSalaryProcess[1, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                //FlxGrdSalaryProcess[0, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                //FlxGrdSalaryProcess[1, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                //FlxGrdSalaryProcess[0, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                //FlxGrdSalaryProcess[1, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                FlxGrdSalaryProcess[0, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                FlxGrdSalaryProcess[1, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                FlxGrdSalaryProcess[0, 6 + 7 + dt.Rows.Count * 3] = "Total";
                FlxGrdSalaryProcess[1, 6 + 7 + dt.Rows.Count * 3] = "Total";

                FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowEditing = true;
                FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowEditing = true;
                FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowEditing = false;
                FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowEditing = false;
                FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowEditing = false;

                FlxGrdSalaryProcess.Rows[0].AllowMerging = true;
                FlxGrdSalaryProcess.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxGrdSalaryProcess.Rows[1].AllowMerging = true;
                FlxGrdSalaryProcess.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlxGrdSalaryProcess.Cols[0].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[1].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[2].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[4].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[5].AllowMerging = true;


                FlxGrdSalaryProcess.Cols[6 + 0 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 1 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowMerging = true;
                FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowMerging = true;

                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();
                dt1 = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "Process");
                dt2 = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "OTHRSProcess1");
                DataTable Found1 = new DataTable();
                if (dt1.Rows.Count > 0)
                {
                    string Othours = "0";
                    string Othours1 = "0";
                    double TotalOT = 0.00, TotalTiffen = 0.00;
                    TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                    TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                    double TotalTimeHours = 0.00;
                    double TotalTimeMIN = 0.00;
                    double TmpTimeHours = 0.00;
                    double TmpTimeMin = 0.00;
                    for (int count = 0; count < dt1.Rows.Count; count++)
                    {

                        FlxGrdSalaryProcess.Rows.Add();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 1] = dt1.Rows[count]["EmployeeCode"].ToString();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 2] = dt1.Rows[count]["EmployeeName"].ToString();
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 3] = 0.00;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 4] = dt1.Rows[count]["FirstAmount"];
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 5] = dt1.Rows[count]["SecondAmount"];
                        TmpCount = 0;
                        TotalTiffen = 0.00;
                        TotalOT = 0.00;
                        TotalTime = new TimeSpan(0, 0, 0);
                        TotalTimeHours = TotalTimeMIN = TmpTimeHours = TmpTimeMin = 0.00;
                        for (int count1 = 0; count1 < dt.Rows.Count; count1++)
                        {
                            var Results1 = from row in dt2.AsEnumerable()
                                           where ((row.Field<string>("EmployeeCode") == dt1.Rows[count]["EmployeeCode"].ToString()) && (row.Field<string>("AttendanceDate") == Convert.ToString(FlxGrdSalaryProcess[0, TmpCount + 6])))
                                           select row;
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                if (Convert.ToString(Found1.Rows[0]["OTHours"]) != "")
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = Found1.Rows[0]["OTHours"];
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = Found1.Rows[0]["FoodAllowance"];
                                    TotalTiffen = TotalTiffen + Convert.ToDouble(Found1.Rows[0]["FoodAllowance"]);
                                    Othours = Convert.ToString(Found1.Rows[0]["OTHours"]).Substring(0, 2);
                                    Othours1 = Convert.ToString(Found1.Rows[0]["OTHours"]).Substring(3, 2);

                                    if (TxtFromDate.Text.Substring(3, 2) == TxtToDate.Text.Substring(3, 2))
                                    {
                                        if (Convert.ToDouble(Othours1) > 0)
                                        {
                                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                            TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                            TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                            TmpTimeHours = int.Parse(Othours);
                                            TmpTimeMin = int.Parse(Othours1);
                                            TotalTimeHours += TmpTimeHours;
                                            TotalTimeMIN += TmpTimeMin;
                                            TotalTime += TmpTime;
                                        }
                                        else
                                        {
                                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                            TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                            TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                            TmpTimeHours = int.Parse(Othours);
                                            TmpTimeMin = int.Parse(Othours1);
                                            TotalTimeHours += TmpTimeHours;
                                            TotalTimeMIN += TmpTimeMin;
                                            TotalTime += TmpTime;
                                        }
                                    }
                                    else if (TxtFromDate.Text.Substring(3, 2) != TxtToDate.Text.Substring(3, 2))
                                    {
                                        if (Convert.ToString(FlxGrdSalaryProcess[0, TmpCount + 6]).Substring(3, 2) == TxtFromDate.Text.Substring(3, 2))
                                        {
                                            if (Convert.ToDouble(Othours1) > 0)
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                            else
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["FirstAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                        }
                                        else
                                        {
                                            if (Convert.ToDouble(Othours1) > 0)
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble((Convert.ToDouble(Othours) + System.Math.Round(Convert.ToDouble(Othours1) / 60, 2)) * Convert.ToDouble(dt1.Rows[count]["SecondAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                            else
                                            {
                                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Convert.ToDouble(Convert.ToDouble(Othours) * Convert.ToDouble(dt1.Rows[count]["SecondAmount"])).ToString("F2");
                                                TotalOT += Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7]);
                                                TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                                                TmpTimeHours = int.Parse(Othours);
                                                TmpTimeMin = int.Parse(Othours1);
                                                TotalTimeHours += TmpTimeHours;
                                                TotalTimeMIN += TmpTimeMin;
                                                TotalTime += TmpTime;
                                            }
                                        }
                                    }

                                }
                                else
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = "00:00:00";
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = 0;
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = "0.00";
                                }
                            }
                            else
                            {
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = "00:00:00";
                                //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = 0;
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = 0;
                                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = "0.00";
                            }
                            Othours1 = "0";
                            Othours = "0";
                            TmpCount += 3;
                            Found1.Rows.Clear();
                        }
                        double NewHours = (TotalTimeMIN - TotalTimeMIN % 60) / 60;
                        TotalTimeMIN = (TotalTimeMIN - NewHours * 60);
                        NewHours = NewHours + TotalTimeHours;
                        string Hours = "", TimeMIN = "";
                        if (NewHours < 10)
                        {
                            Hours = "0" + NewHours;
                        }
                        else
                        {
                            Hours = Convert.ToString(NewHours);
                        }
                        if (TotalTimeMIN < 10)
                        {
                            TimeMIN = "0" + TotalTimeMIN;
                        }
                        else
                        {
                            TimeMIN = Convert.ToString(TotalTimeMIN);
                        }
                   

                      //  FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 0 + dt.Rows.Count * 3] = Hours + ":" + TimeMIN + ":" + "00";
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 0 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 2 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 1 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 2 + dt.Rows.Count * 3] = 0;

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 3 + dt.Rows.Count * 3] = 0;
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 4 + dt.Rows.Count * 3] = 0;

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 5 + dt.Rows.Count * 3] = Math.Round(TotalOT, 0);

                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 1 + dt.Rows.Count * 3] = Math.Round(TotalOT, 0);
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 4 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 5 + dt.Rows.Count * 3] = 0;
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3] = Math.Round(Math.Round((TotalOT), 0) * (1.75 / 100), 0);
                        //FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 7 + dt.Rows.Count * 3] = Math.Round((TotalOT), 0) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3]);

                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3] = Math.Round(Math.Round((TotalOT), 0) * (1.75 / 100), 0);
                        FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 7 + dt.Rows.Count * 3] = Math.Round((TotalOT), 0) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3]);
                    }
                }
                SWNOWRowHeaderNocomp(FlxGrdSalaryProcess);
                FlxGrdSalaryProcess.AutoSizeCols();
            }

        }

    

        public void SWNOWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 2; y++)
                {
                    gv[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("HR", "OT Calculation");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtLocationCode.Enabled = true;
                TxtFromDate.Enabled = true;
                TxtToDate.Enabled = true;
                dpkFromDate.Enabled = true;
                dPkTodate.Enabled = true;
                BtnProcess.Enabled = true;
                TxtLocationCode.Clear();
                FlxGrdSalaryProcess.Rows.Count = 2;
                TxtLocationCode.Focus();
            }
        }

        private void FlxGrdSalaryProcess_LeaveEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

        }

        private void FlxGrdSalaryProcess_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            if (Convert.ToString(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 3 + TmpData * 3]) == "")
            {
                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 3 + TmpData * 3] = 0;
            }
            if (Convert.ToString(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 5 + TmpData * 3]) == "")
            {
                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 5 + TmpData * 3] = 0;
            }

            if (Convert.ToString(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 3 + TmpData * 3]) == ".")
            {
                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 3 + TmpData * 3] = 0;
            }
            if (Convert.ToString(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 5 + TmpData * 3]) == ".")
            {
                FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 5 + TmpData * 3] = 0;
            }

            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 4 + TmpData * 3] = Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 1 + TmpData * 3]) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 2 + TmpData * 3]) + Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 3 + TmpData * 3]);
            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 6 + TmpData * 3] = Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 4 + TmpData * 3]) - Convert.ToDouble(FlxGrdSalaryProcess[FlxGrdSalaryProcess.Row, 6 + 5 + TmpData * 3]);

        }


        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (Convert.ToString(FlxGrdSalaryProcess[1, 1]) != "")
                    {
                        if (Convert.ToString(FlxGrdSalaryProcess[2, 1]) != "")
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {
                                DataTable dt = new DataTable();
                                dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "CheckRepeat");
                                if (Convert.ToInt32(dt.Rows[0]["CheckRepeat"]) > 0)
                                {
                                    MessageBox.Show("This between dates already Processed!!!", SW.strCompanyName);
                                    return;
                                }
                            }
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Code should not be empty", SW.strCompanyName);
                        FlxGrdSalaryProcess.Select(1, 1);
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertAttandanceEntry(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertAttandanceEntry(StrFlagtype);
            }
        }

        private void InsertAttandanceEntry(String Type)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt1 = new DataTable();
                dt1 = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "CheckRepeat");
                if (Convert.ToInt32(dt1.Rows[0]["CheckRepeat"]) > 0)
                {
                    MessageBox.Show("This between dates already Processed!!!", SW.strCompanyName);
                    return;
                }
            }
            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("AccYear", typeof(String)));
            dtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("PBasic", typeof(String)));
            dtData.Columns.Add(new DataColumn("FirstOTAmount", typeof(String)));
            dtData.Columns.Add(new DataColumn("SecondOTAmount", typeof(String)));
            dtData.Columns.Add(new DataColumn("OTDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("OTHours", typeof(String)));
            dtData.Columns.Add(new DataColumn("OTAmount", typeof(String)));
            dtData.Columns.Add(new DataColumn("OTTiffen", typeof(String)));
            dtData.Columns.Add(new DataColumn("HRS1", typeof(String)));
            dtData.Columns.Add(new DataColumn("HRS2", typeof(String)));
            dtData.Columns.Add(new DataColumn("TotalHours", typeof(String)));
            dtData.Columns.Add(new DataColumn("Wage1", typeof(String)));
            dtData.Columns.Add(new DataColumn("Wage2", typeof(String)));
            dtData.Columns.Add(new DataColumn("TotalWages", typeof(String)));
            dtData.Columns.Add(new DataColumn("TotalTiffen", typeof(String)));
            dtData.Columns.Add(new DataColumn("Meals", typeof(String)));
            dtData.Columns.Add(new DataColumn("NetAmount", typeof(String)));
            dtData.Columns.Add(new DataColumn("Adv", typeof(String)));
            dtData.Columns.Add(new DataColumn("ESI", typeof(String)));
            dtData.Columns.Add(new DataColumn("Total", typeof(String)));
            dtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            for (int i = 2; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                int TmpCount = 0;
                for (int k = 0; k < TmpData; k++)
                {
                    DtRow = dtData.NewRow();
                    DtRow["LocationCode"] = TxtLocationCode.Text;
                 
                    DtRow["AccYear"] = MdlAuto.StrAccYear;
                    DtRow["EmployeeCode"] = FlxGrdSalaryProcess[i, 1];
                    DtRow["PBasic"] = FlxGrdSalaryProcess[i, 3];
                    DtRow["FirstOTAmount"] = FlxGrdSalaryProcess[i, 4];
                    DtRow["SecondOTAmount"] = FlxGrdSalaryProcess[i, 5];

                    DtRow["OTDate"] = FlxGrdSalaryProcess[i, 6 + TmpCount];
                   // DtRow["OTDate"] = FlxGrdSalaryProcess[0, 6 + TmpCount];
                    DtRow["OTHours"] = FlxGrdSalaryProcess[i, 6 + TmpCount];
                    DtRow["OTAmount"] = FlxGrdSalaryProcess[i, 7 + TmpCount];
                    DtRow["OTTiffen"] = FlxGrdSalaryProcess[i, 8 + TmpCount];

                    DtRow["HRS1"] = FlxGrdSalaryProcess[i, 6 + 0 + TmpData];
                    DtRow["HRS2"] = FlxGrdSalaryProcess[i, 6 + 1 + TmpData];
                    DtRow["TotalHours"] = FlxGrdSalaryProcess[i, 6 + 2 + TmpData];
                    DtRow["Wage1"] = FlxGrdSalaryProcess[i, 6 + 3 + TmpData];
                    DtRow["Wage2"] = FlxGrdSalaryProcess[i, 6 + 4 + TmpData];
                    DtRow["TotalWages"] = FlxGrdSalaryProcess[i, 6 + 5 + TmpData];
                    DtRow["TotalTiffen"] = FlxGrdSalaryProcess[i, 6 + 6 + TmpData];
                    DtRow["Meals"] = FlxGrdSalaryProcess[i, 6 + 7 + TmpData];
                    DtRow["NetAmount"] = FlxGrdSalaryProcess[i, 6 + 8 + TmpData];
                    DtRow["Adv"] = FlxGrdSalaryProcess[i, 6 + 9 + TmpData];
                    DtRow["ESI"] = FlxGrdSalaryProcess[i, 6 + 10 + TmpData];
                    DtRow["Total"] = FlxGrdSalaryProcess[i, 6 + 11 + TmpData];
                    DtRow["UserId"] = MdlAuto.StrUserName;
                    dtData.Rows.Add(DtRow);
                    dtallowcate = dtData;
                    TmpCount += 3;
                }
            }

           dt = BlayerObj.InsertOTCalculation(dtallowcate, Type, TxtFromDate.Text, TxtLocationCode.Text, TxtToDate.Text);

            StrErrorResult = BlayerObj.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "OT Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxGrdSalaryProcess.Rows.Count=1;

                TxtLocationCode.Enabled = true;
                TxtFromDate.Enabled = true;
                TxtToDate.Enabled = true;
                dpkFromDate.Enabled = true;
                dPkTodate.Enabled = true;
                BtnProcess.Enabled = true;
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void DisplayDt()
        {
            DataTable dt1 = new DataTable();
            dt1 = BlayerObj.SelectOTCalculation(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 1]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 3]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 4]), "SelectHd");
            if (dt1.Rows.Count > 0)
            {
                this.FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);

                TxtLocationCode.Text = Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 1]);
                TxtLocationName.Text = Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 2]);
                TxtFromDate.Text = Convert.ToDateTime(FlxSOTConfirmation[FlxSOTConfirmation.Row, 3]).ToString("dd/MM/yyyy");
                TxtToDate.Text = Convert.ToDateTime(FlxSOTConfirmation[FlxSOTConfirmation.Row, 4]).ToString("dd/MM/yyyy");

                TxtLocationCode.Enabled = false;
                TxtFromDate.Enabled = false;
                TxtToDate.Enabled = false;
                dpkFromDate.Enabled = false;
                dPkTodate.Enabled = false;
                BtnProcess.Enabled = false;

                FlxGrdSalaryProcess.Rows.Fixed = 2;
                FlxGrdSalaryProcess.Rows.Count = 2;
                FlxGrdSalaryProcess.AllowMerging = AllowMergingEnum.FixedOnly;
                FlxGrdSalaryProcess.AllowDragging = AllowDraggingEnum.Both;
                FlxGrdSalaryProcess.AllowFreezing = AllowFreezingEnum.Both;
                DataTable dt = new DataTable();
           
                dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtFromDate.Text, TxtToDate.Text, "BetweenDates");
                TmpData = dt.Rows.Count;
                FlxGrdSalaryProcess.Cols.Count = 6 + 8 + dt.Rows.Count * 3;

                for (int count = 0; count < 6 + 3 + dt.Rows.Count * 3; count++)
                {
                    FlxGrdSalaryProcess.Cols[count].AllowEditing = false;
                }
                FlxGrdSalaryProcess.Cols[3].Visible = false;
                if (dt.Rows.Count > 0)
                {
                    FlxGrdSalaryProcess[0, 0] = "SL NO";
                    FlxGrdSalaryProcess[1, 0] = "SL NO";
                    FlxGrdSalaryProcess[0, 1] = "Employee Code";
                    FlxGrdSalaryProcess[1, 1] = "Employee Code";
                    FlxGrdSalaryProcess[0, 2] = "Employee Name";
                    FlxGrdSalaryProcess[1, 2] = "Employee Name";
                    FlxGrdSalaryProcess[0, 3] = "Basic";
                    FlxGrdSalaryProcess[1, 3] = "Basic";
                    FlxGrdSalaryProcess[0, 4] = "First OT Amount";
                    FlxGrdSalaryProcess[1, 4] = "First OT Amount";
                    FlxGrdSalaryProcess[0, 5] = "Second OT Amount";
                    FlxGrdSalaryProcess[1, 5] = "Second OT Amount";

                    FlxGrdSalaryProcess[0, 6 + 0 + dt.Rows.Count * 3] = "Total HR";
                    FlxGrdSalaryProcess[1, 6 + 0 + dt.Rows.Count * 3] = "Total HR";
                    FlxGrdSalaryProcess[0, 6 + 1 + dt.Rows.Count * 3] = "Total Wages";
                    FlxGrdSalaryProcess[1, 6 + 1 + dt.Rows.Count * 3] = "Total Wages";
                    FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].Visible = false;
                    FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].Visible = false;
                    FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].Visible = false;
                    FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].Visible = false;


                    FlxGrdSalaryProcess[0, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                    FlxGrdSalaryProcess[1, 6 + 2 + dt.Rows.Count * 3] = "Total Tiffen";
                    FlxGrdSalaryProcess[0, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                    FlxGrdSalaryProcess[1, 6 + 3 + dt.Rows.Count * 3] = "Meals";
                    FlxGrdSalaryProcess[0, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                    FlxGrdSalaryProcess[1, 6 + 4 + dt.Rows.Count * 3] = "Net Amount";
                    FlxGrdSalaryProcess[0, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                    FlxGrdSalaryProcess[1, 6 + 5 + dt.Rows.Count * 3] = "Adv";
                    FlxGrdSalaryProcess[0, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                    FlxGrdSalaryProcess[1, 6 + 6 + dt.Rows.Count * 3] = "ESI";
                    FlxGrdSalaryProcess[0, 6 + 7 + dt.Rows.Count * 3] = "Total";
                    FlxGrdSalaryProcess[1, 6 + 7 + dt.Rows.Count * 3] = "Total";

                    FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowEditing = true;
                    FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowEditing = true;
                    FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowEditing = false;
                    FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowEditing = false;
                    FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowEditing = false;
                    FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowEditing = false;

                    int TmpCount = 0;
                    for (int count = 0; count < dt.Rows.Count; count++)
                    {
                        FlxGrdSalaryProcess[0, TmpCount + 6] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                        FlxGrdSalaryProcess[0, TmpCount + 7] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                        FlxGrdSalaryProcess[0, TmpCount + 8] = Convert.ToDateTime(dt.Rows[count]["Date"]).ToString("dd/MM/yyyy");
                        FlxGrdSalaryProcess[1, TmpCount + 6] = "OT Hours";
                        FlxGrdSalaryProcess[1, TmpCount + 7] = "OT Amount";
                        FlxGrdSalaryProcess.Cols[TmpCount + 8].Visible = false;
                        FlxGrdSalaryProcess[1, TmpCount + 8] = "OT Tiffen";
                        TmpCount += 3;
                    }
                    FlxGrdSalaryProcess.Rows[0].AllowMerging = true;
                    FlxGrdSalaryProcess.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    FlxGrdSalaryProcess.Rows[1].AllowMerging = true;
                    FlxGrdSalaryProcess.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    FlxGrdSalaryProcess.Cols[0].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[1].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[2].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[4].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[5].AllowMerging = true;


                    FlxGrdSalaryProcess.Cols[6 + 0 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 1 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 2 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 3 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 4 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 5 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 6 + dt.Rows.Count * 3].AllowMerging = true;
                    FlxGrdSalaryProcess.Cols[6 + 7 + dt.Rows.Count * 3].AllowMerging = true;


                    DataTable dt2 = new DataTable();
                    dt2 = BlayerObj.SelectOTCalculation(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 1]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 3]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 4]), "SelectDt");
                    DataTable Found1 = new DataTable();
                    if (dt1.Rows.Count > 0)
                    {
                        for (int count = 0; count < dt1.Rows.Count; count++)
                        {

                            FlxGrdSalaryProcess.Rows.Add();
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 1] = dt1.Rows[count]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 2] = dt1.Rows[count]["EmployeeName"].ToString();
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 3] = dt1.Rows[count]["PBasic"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 4] = dt1.Rows[count]["FirstOTAmount"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 5] = dt1.Rows[count]["SecondOTAmount"];

                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 0 + dt.Rows.Count * 3] = dt1.Rows[count]["TotalHours"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 1 + dt.Rows.Count * 3] = dt1.Rows[count]["TotalWages"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 2 + dt.Rows.Count * 3] = dt1.Rows[count]["TotalTiffen"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 3 + dt.Rows.Count * 3] = dt1.Rows[count]["Meals"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 4 + dt.Rows.Count * 3] = dt1.Rows[count]["NetAmount"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 5 + dt.Rows.Count * 3] = dt1.Rows[count]["Adv"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 6 + dt.Rows.Count * 3] = dt1.Rows[count]["ESI"];
                            FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, 6 + 7 + dt.Rows.Count * 3] = dt1.Rows[count]["Total"];

                            TmpCount = 0;

                            for (int count1 = 0; count1 < dt.Rows.Count; count1++)
                            {
                                var Results1 = from row in dt2.AsEnumerable()
                                               where ((row.Field<string>("EmployeeCode") == dt1.Rows[count]["EmployeeCode"].ToString()) && (row.Field<string>("OTDate") == Convert.ToString(FlxGrdSalaryProcess[0, TmpCount + 6])))
                                               select row;
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = Found1.Rows[0]["OTHours"];
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = Found1.Rows[0]["OTAmount"];
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = Found1.Rows[0]["OTTiffen"];

                                }
                                else
                                {
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 6] = "00:00:00";
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 8] = 0;
                                    FlxGrdSalaryProcess[FlxGrdSalaryProcess.Rows.Count - 1, TmpCount + 7] = "0.00";
                                }
                                TmpCount += 3;
                                Found1.Rows.Clear();
                            }

                           
                        }
                    }
                    SWNOWRowHeaderNocomp(FlxGrdSalaryProcess);
                    FlxGrdSalaryProcess.AutoSizeCols();
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("");
        }

        private void FillGrid(string Type)
        {
             DataTable dt = new DataTable();
             if (Type == "")
             {
                 dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtsFromDate.Text, TxtSToDate.Text, "Fill");
             }
             else
             {
                 dt = BlayerObj.SelectOTCalculation(TxtLocationCode.Text, TxtsFromDate.Text, TxtSToDate.Text, "TextChanged");
             }
             FlxSOTConfirmation.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int count = 1; count <= dt.Rows.Count; count++)
                {
                    FlxSOTConfirmation.Rows.Add();
                    FlxSOTConfirmation[count, 1] = dt.Rows[count - 1]["LocationCode"].ToString();
                    FlxSOTConfirmation[count, 2] = dt.Rows[count - 1]["LocationName"].ToString();
                    FlxSOTConfirmation[count, 3] = dt.Rows[count - 1]["FromDate"];
                    FlxSOTConfirmation[count, 4] = dt.Rows[count - 1]["ToDate"];
                }
            }
        }

        private void txtsDate_TextChanged(object sender, EventArgs e)
        {
            FillGrid("TextChanged");
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtsFromDate.Clear();
            TxtSToDate.Clear();
            FillGrid("");
        }

        private void FlxSOTConfirmation_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlxSOTConfirmation.Row;
            int CurrentRow1 = FlxSOTConfirmation.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]) != "")
                {
                    if (FlxSOTConfirmation.ColSel == 5)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayDt();
                        TblOT.SelectedTab = Add;
                        FlxSOTConfirmation.Col = 1;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (FlxSOTConfirmation.ColSel == 6)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BlayerObj.SelectOTCalculation(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 1]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 3]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 4]), "Delete");
                            StrDeleteErrorResult = BlayerObj.checkErrorinDatatableDelete(DeleteDtData);
                            FlxSOTConfirmation.Col = 1;
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                SW.SetFunctionalrights("HR", "OT Calculation");
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);
                                SW.SWCntrlsClear(this);
                                StrAction = "Save";
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid("");
                        }
                        FlxSOTConfirmation.Col = 1;
                    }
                }
            }
        }

        private void TblOT_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblOT.SelectedTab.Text == "Edit")
            {
                FillGrid("");
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);

                    TxtLocationCode.Enabled = true;
                    TxtFromDate.Text = "";
                    TxtToDate.Text = "";
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
           
        }

        private void dpkAttendanceDate_Validating(object sender, CancelEventArgs e)
        {

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdSalaryProcess_KeyPressEdit(object sender, KeyPressEditEventArgs e)
        {
            if (FlxGrdSalaryProcess.Col == 6 + 3 + TmpData * 3 || FlxGrdSalaryProcess.Col == 6 + 5 + TmpData * 3)
            {
                if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                    && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                    && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                    && e.KeyChar != '9' && e.KeyChar != '.' && e.KeyChar != '\b')
                {
                    e.Handled = true;
                    return;
                }
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid("TextChanged");
        }

        private void dpkFromDate_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDate.Text = Convert.ToDateTime(dpkFromDate.Text).ToString("dd/MM/yyyy");
        }

        private void dPkTodate_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(dPkTodate.Text).ToString("dd/MM/yyyy");
        }

        private void dpkFromDate_Validated(object sender, EventArgs e)
        {
            if (TxtFromDate.Text != "")
            {
                if (TxtToDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                    {
                        TxtFromDate.Clear();

                    }
                }
            }
        }

        private void dPkTodate_Validated(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "")
            {
                if (TxtFromDate.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                    {
                        TxtToDate.Clear();
                    }
                }
            }
        }

        private void TxtFromDate_Validated(object sender, EventArgs e)
        {
            if (TxtFromDate.Text != "")
            {
                if (SW.ValidateLeafYear(TxtFromDate) == false)
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Clear();

                        }
                    }
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtFromDate.Clear();
                }
            }
        }

        private void TxtToDate_Validated(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "")
            {
                if (SW.ValidateLeafYear(TxtToDate) == false)
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                    {
                        TxtToDate.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtToDate.Clear();
                }
            }
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFromDate, e);
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtToDate, e);
        }

        private void TxtsFromDate_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FromDate");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
            FrmV.ShowDialog(this);
        }

        private void TxtsFromDate_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("FromDate");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtsFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FromDate");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCALCULATION");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtsFromDate_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void button2_Click(object sender, EventArgs e)
        {
            FillGrid("TextChanged");
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            String othrs = "0.00";
            othrs = SW.SWGet_Name("Applicable", "PayrollRules", "Applicable", "1");
            if (othrs == "1")
            {
                OTHRSCHANGES();
            }
            else
            {
                OTHoURSNORMALPROCESS();
            }


        }

    }
}
