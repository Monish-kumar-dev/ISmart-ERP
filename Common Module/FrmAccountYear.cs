using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmAccountYear : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmAccountYear()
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

        private void FrmAccountYear_Load(object sender, EventArgs e)
        {
            try
            {
                //int DefaultWidth = 1024, CurrentWidth = 0, WidthDiff = 0;
                //CurrentWidth = this.Width;
                //WidthDiff = CurrentWidth - DefaultWidth;

                //int DefaultHeight = 768, CurrentHeight = 0, HeightDiff = 0;
                //CurrentHeight = this.Height;
                //HeightDiff = CurrentHeight - DefaultHeight;

                //var FormControls = from Control control in this.Controls
                //                   orderby control.TabIndex
                //                   select control;
                //foreach (Control AllControl in FormControls)
                //{
                //    Point locationOnForm = AllControl.FindForm().PointToClient(
                //     AllControl.Parent.PointToScreen(AllControl.Location));
                //    AllControl.Location = new Point(locationOnForm.X + (WidthDiff / 2), locationOnForm.Y );
                //}
                String TmpAccYr = null;
                String TmpAccYr1 = null;
                String TmpAccYr2 = null;
                int TmpFinYr = 0;
                int TmpBegYr = 0;
                String Tmpfile = null;
                int Yr = 0;
                int IncNo = 0;
                TmpAccYr = SW.SWGenAccYear();
                TmpBegYr = 2014;
                TmpAccYr2 = TmpAccYr.Substring(5, 4);
                TmpAccYr1 = TmpAccYr.Substring(0, 4);
                TmpFinYr = Convert.ToInt32(TmpAccYr2.ToString());
                IncNo = 1;
                for (Yr = TmpBegYr; Yr <= TmpFinYr - 1; Yr++)
                {
                    Tmpfile = Convert.ToInt32(Yr.ToString()) - 1 + "-" + Convert.ToInt32(Yr.ToString());
                    ListAccountYear.Items.Add(Tmpfile);
                    IncNo = IncNo + 1;
                }
                ListAccountYear.Items.Add(TmpAccYr);
                ListAccountYear.SelectedIndex = IncNo - 1;
                //SW.SWFormColor(this);
                BtnSubmit.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAccountYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ListAccountYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (Convert.ToInt32(e.KeyCode) == Convert.ToInt32(Keys.Enter))
                {
                    MdlAuto.StrAccYear = this.ListAccountYear.Text;
                    this.Hide();
                    String EmployeeCode = "";
                    EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    MdlAuto.UserType = SW.SWGet_Name("UserType", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    //if (MdlAuto.MasterLogin == false)
                    //{
                    //    if (MdlAuto.UserType != "Guest")
                    //    {
                    //        int IntIncNo = 0;
                    //        IntIncNo = SW.SWGetMaxValue("Tbl_DailyTimeSheetHt", "IncNo", "", "EmployeeCode", EmployeeCode, "");
                    //        int intDailyTimeSheet = 0;
                    //        intDailyTimeSheet = Convert.ToInt16(SW.SWGet_Name("DailyTimeSheet", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode));
                    //        if (intDailyTimeSheet == 1)
                    //        {
                    //            String StrEntryDate = "";
                    //            if (IntIncNo > 0)
                    //            {
                    //                StrEntryDate = Convert.ToDateTime(SW.SWGet_Name("WorkedDate", "Tbl_DailyTimeSheetHt", "IncNo", IntIncNo.ToString())).ToString("dd/MM/yyyy");
                    //            }
                    //            if (StrEntryDate == SW.SWDateNow().ToString("dd/MM/yyyy") || StrEntryDate == Convert.ToDateTime(MdlAuto.PreviousLoginDate).ToString("dd/MM/yyyy"))
                    //            {
                    //                FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    //                HomeScreen.Show();
                    //            }
                    //            else
                    //            {
                    //                if (Convert.ToString(MdlAuto.PreviousLoginDate) == "")
                    //                {
                    //                    FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    //                    HomeScreen.Show();
                    //                }
                    //                else if (Convert.ToDateTime(MdlAuto.PreviousLoginDate).ToString("dd/MM/yyyy") == SW.SWDateNow().ToString("dd/MM/yyyy"))
                    //                {
                    //                    FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    //                    HomeScreen.Show();
                    //                }
                    //                else
                    //                {
                    //                    FrmDailyTimeSheet DailyTimeSheet = new FrmDailyTimeSheet();
                    //                    DailyTimeSheet.ShowDialog();
                    //                }
                    //            }
                    //        }
                    //        else
                    //        {
                    //            FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    //            HomeScreen.Show();
                    //        }
                    //    }
                    //    else
                    //    {
                    //        FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    //        HomeScreen.Show();
                    //    }
                    //}
                    //else
                    //{
                        FrmHomeScreen HomeScreen = new FrmHomeScreen();
                        HomeScreen.Show();
                    //}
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrAccYear = this.ListAccountYear.Text;
                this.Hide();

                String EmployeeCode = "";
                EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                MdlAuto.UserType = SW.SWGet_Name("UserType", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //if (MdlAuto.MasterLogin == false)
                //{
                //    if (MdlAuto.UserType != "Guest")
                //    {
                //        int IntIncNo = 0; IntIncNo = SW.SWGetMaxValue("Tbl_DailyTimeSheetHt", "IncNo", "", "EmployeeCode", EmployeeCode, "");
                //        int intDailyTimeSheet = 0;
                //        intDailyTimeSheet = Convert.ToInt16(SW.SWGet_Name("DailyTimeSheet", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode));
                //        if (intDailyTimeSheet == 1)
                //        {
                //            String StrEntryDate = "";
                //            if (IntIncNo > 0)
                //            {
                //                StrEntryDate = Convert.ToDateTime(SW.SWGet_Name("WorkedDate", "Tbl_DailyTimeSheetHt", "IncNo", IntIncNo.ToString())).ToString("dd/MM/yyyy");
                //            }
                //            if (StrEntryDate == SW.SWDateNow().ToString("dd/MM/yyyy") || StrEntryDate == Convert.ToDateTime(MdlAuto.PreviousLoginDate).ToString("dd/MM/yyyy"))
                //            {
                //                FrmHomeScreen HomeScreen = new FrmHomeScreen();
                //                HomeScreen.Show();
                //            }
                //            else
                //            {
                //                if (Convert.ToString(MdlAuto.PreviousLoginDate) == "")
                //                {
                //                    FrmHomeScreen HomeScreen = new FrmHomeScreen();
                //                    HomeScreen.Show();
                //                }
                //                else if (Convert.ToDateTime(MdlAuto.PreviousLoginDate).ToString("dd/MM/yyyy") == SW.SWDateNow().ToString("dd/MM/yyyy"))
                //                {
                //                    FrmHomeScreen HomeScreen = new FrmHomeScreen();
                //                    HomeScreen.Show();
                //                }
                //                else
                //                {
                //                    FrmDailyTimeSheet DailyTimeSheet = new FrmDailyTimeSheet();
                //                    DailyTimeSheet.ShowDialog();
                //                }
                //            }
                //        }
                //        else
                //        {
                //            FrmHomeScreen HomeScreen = new FrmHomeScreen();
                //            HomeScreen.Show();
                //        }
                //    }
                //    else
                //    {
                //        FrmHomeScreen HomeScreen = new FrmHomeScreen();
                //        HomeScreen.Show();
                //    }
                //}
                //else
                //{
                    FrmHomeScreen HomeScreen = new FrmHomeScreen();
                    HomeScreen.Show();
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                String PreviousLoginDate = "a";
                if (Convert.ToDateTime(MdlAuto.PreviousLoginDate).ToString("dd/MM/yyyy") == Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"))
                {
                    PreviousLoginDate = "";
                }
                this.Close();
                con = SW.SwotConnection();
                con.Open();
                if (PreviousLoginDate == "")
                {
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0,LastLoginDate='' Where UserName='" + MdlAuto.StrUserName + "'", con);
                }
                else
                {
                    cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0,LastLoginDate=Convert(datetime,'" + MdlAuto.PreviousLoginDate + "',103) Where UserName='" + MdlAuto.StrUserName + "'", con);
                }
                TheReader = cmd.ExecuteReader();
                FrmLogin Login = new FrmLogin();
                Login.Show();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private bool _altF4Pressed = false;

        private void FrmAccountYear_KeyDown(object sender, KeyEventArgs e)
        {
            _altF4Pressed = false;
            if (e.Alt && e.KeyCode == Keys.F4)
                _altF4Pressed = true;
        }

        private void FrmAccountYear_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (_altF4Pressed)
            {
                if (e.CloseReason == CloseReason.UserClosing)
                    e.Cancel = true;
                _altF4Pressed = false;
            }
            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
        }
    }
}
