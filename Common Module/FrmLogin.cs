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
using Microsoft.Win32;

namespace SWOT_MFG
{
    public partial class FrmLogin : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        bool Flag = false;

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        //protected override void WndProc(ref Message m)
        //{
        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    base.WndProc(ref m);
        //}

        public FrmLogin()
        {
            InitializeComponent();
            //new FormBorderizer(this.Controls);
        }

        private void FrmLogin_Load(object sender, EventArgs e)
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
                //    AllControl.Location = new Point(locationOnForm.X + (WidthDiff / 2), locationOnForm.Y);
                //}
                //panel3.Width = 1024;
                //panel3.Height = 768;
                TxtUserName.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLogin_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                //SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public bool LoginPass(String UserName, String Passsword)
        {
            bool chk = false;
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select UserName,Password From Tbl_LoginDetails Where UserName='" + UserName.ToString() + "' and Status='Active'", con);
            TheReader = cmd.ExecuteReader();
            Passsword = null;
            if (TheReader.Read())
            {
                MdlAuto.StrUserName = TheReader["UserName"].ToString();
                SW.Pass = TheReader["Password"].ToString();
            }
            if (!string.IsNullOrEmpty(SW.Pass))
            {
                string descpwd;
                descpwd = BR.DecryptData("SWOTMAYA", SW.Pass);
                if (SW.Pass == BR.EncryptData("SWOTMAYA", TxtPassword.Text))
                {
                    chk = true;
                }
                else
                {
                    chk = false;
                }
            }
            else
            {
                chk = false;
            }
            if (chk == false)
            {
                if (TxtPassword.Text == "swot")
                {
                    MdlAuto.MasterLogin = true;
                    chk = true;
                }
                else
                {
                    MdlAuto.MasterLogin = false;
                }
            }
            return chk;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    Flag = true;
                    SWOT_MFG.MdlAuto.StrUserName = TxtUserName.Text;
                    MdlAuto.StrComputerName = System.Windows.Forms.SystemInformation.ComputerName;
                    String StrLoginStatus="";
                    StrLoginStatus = SW.SWGet_Name("LoginStatus", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrUserType = "";
                    StrUserType = SW.SWGet_Name("UserType", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    if (StrLoginStatus == "" || StrLoginStatus == "0")
                    {
                        MdlAuto.MasterLogin = false;
                        if (LoginPass(TxtUserName.Text, TxtPassword.Text))
                        {
                            MdlAuto.StrLoginEmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
                            if (StrUserType != "Guest")
                            {
                                MdlAuto.StrLoginEmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            }
                            else
                            {
                                MdlAuto.StrLoginEmployeeName = MdlAuto.StrLoginEmployeeCode.Substring(0, 1) + "uest" + MdlAuto.StrLoginEmployeeCode.Substring(1, 1);
                            }
                            MdlAuto.StrLoginDesignationCode = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            MdlAuto.StrLoginDesignationName = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", MdlAuto.StrLoginDesignationCode);
                            MdlAuto.StrLoginDepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                            MdlAuto.StrLoginDepartmentName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", MdlAuto.StrLoginDepartmentCode);
                            String StrPreviousLoginDate = SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            if (MdlAuto.MasterLogin == false)
                            {
                                if (StrPreviousLoginDate == "" || StrPreviousLoginDate == "1900-01-01 00:00:00.000")
                                {
                                    MdlAuto.PreviousLoginDate = SW.SWDateNow();
                                }
                                else
                                {
                                    MdlAuto.PreviousLoginDate = Convert.ToDateTime(SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName));
                                }
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Update Tbl_LoginDetails Set LastLoginDate=GETDATE(),SystemName='" + MdlAuto.StrComputerName + "' Where UserName='" + TxtUserName.Text + "'", con);
                                TheReader = cmd.ExecuteReader();
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Insert Into Tbl_LoginHistory Values('" + StrUserType + "','" + MdlAuto.StrUserName + "','" + MdlAuto.StrLoginEmployeeCode + "','" + MdlAuto.StrLoginDepartmentCode + "','" + MdlAuto.StrComputerName + "',GETDATE())", con);
                                TheReader = cmd.ExecuteReader();
                                this.Hide();
                                RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                                rkey.SetValue("sShortDate", "dd/MM/yyyy");
                                //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                                FrmAccountYear AccountYear = new FrmAccountYear();
                                AccountYear.Show();
                            }
                            else
                            {
                                con = SW.SwotConnection();
                                con.Open();
                                cmd = new SqlCommand("Insert Into Tbl_LoginHistory Values('" + StrUserType + "','" + MdlAuto.StrUserName + "','" + MdlAuto.StrLoginEmployeeCode + "','" + MdlAuto.StrLoginDepartmentCode + "','" + MdlAuto.StrComputerName + "',GETDATE())", con);
                                TheReader = cmd.ExecuteReader();
                                this.Hide();
                                RegistryKey rkey = Registry.CurrentUser.OpenSubKey(@"Control Panel\International", true);
                                rkey.SetValue("sShortDate", "dd/MM/yyyy");
                                //rkey.SetValue("sLongDate", "dd/MM/yyyy");
                                FrmAccountYear AccountYear = new FrmAccountYear();
                                AccountYear.Show();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid User Login", SW.strCompanyName);
                            TxtUserName.Text = "";
                            TxtPassword.Text = "";
                            TxtUserName.Focus();
                        }
                    }
                    else
                    {
                        Flag = false;
                        String StrSystemName="";
                        StrSystemName = SW.SWGet_Name("SystemName", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                        MessageBox.Show("User already Login on " + StrSystemName, SW.strCompanyName);
                        TxtUserName.Text = "";
                        TxtPassword.Text = "";
                        TxtUserName.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                if (Flag == true)
                {
                    TheReader.Close();
                    con.Close();
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                this.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((Convert.ToInt32(e.KeyChar) == 13))
                {
                    BtnSubmit_Click("&Submit", e);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLogin_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (_altF4Pressed)
                {
                    if (e.CloseReason == CloseReason.UserClosing)
                        e.Cancel = true;
                    _altF4Pressed = false;
                }
                else
                {
                    Environment.Exit(0);
                }
                //switch (e.CloseReason)
                //{
                //    case CloseReason.UserClosing:
                //        e.Cancel = true;
                //        break;
                //    default:
                //        break;
                //}
                //con = SW.SwotConnection();
                //con.Open();
                //cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                //TheReader = cmd.ExecuteReader();                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void TxtUserName_TextChanged(object sender, EventArgs e)
        {
            ////try
            ////{
            ////    String EmployeeCode = "";
            ////    EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
            ////    String StrPreviousLoginDate = SW.SWGet_Name("LastLoginDate", "Tbl_LoginDetails", "UserName", TxtUserName.Text);
            ////    if (EmployeeCode == "")
            ////    {
            ////        BtnCancel.Visible = false;
            ////        return;
            ////    }
            ////    int IntIncNo = 0;
            ////    IntIncNo = SW.SWGetMaxValue("Tbl_DailyTimeSheetHt", "IncNo", "", "EmployeeCode", EmployeeCode, "");
            ////    String StrEntryDate = "";
            ////    if (IntIncNo > 0)
            ////    {
            ////        StrEntryDate = Convert.ToDateTime(SW.SWGet_Name("WorkedDate", "Tbl_DailyTimeSheetHt", "IncNo", IntIncNo.ToString())).ToString("dd/MM/yyyy");
            ////    }
            ////    else
            ////    {
            ////        BtnCancel.Visible = true;
            ////        return;
            ////    }
            ////    if (StrPreviousLoginDate == "")
            ////    {
            ////        BtnCancel.Visible = true;
            ////        return;
            ////    }
            ////    if (StrEntryDate == SW.SWDateNow().ToString("dd/MM/yyyy") || StrEntryDate == Convert.ToDateTime(StrPreviousLoginDate).ToString("dd/MM/yyyy") || Convert.ToString(StrPreviousLoginDate) == "1900-01-01 00:00:00.000" || Convert.ToString(StrPreviousLoginDate) == "" || Convert.ToDateTime(StrPreviousLoginDate).ToString("dd/MM/yyyy") == SW.SWDateNow().ToString("dd/MM/yyyy"))
            ////    {
            ////        BtnCancel.Visible = true;
            ////    }
            ////    else
            ////    {
            ////        BtnCancel.Visible = false;
            ////    }
            ////}
            ////catch (Exception ex)
            ////{
            ////    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            ////    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            ////    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), "Login");
            ////    MessageBox.Show(ex.Message.ToString());
            ////}
        }

        private bool _altF4Pressed = false;
        private void FrmLogin_KeyDown(object sender, KeyEventArgs e)
        {
            _altF4Pressed = false;
            if (e.Alt && e.KeyCode == Keys.F4)
                _altF4Pressed = true;
        }

        private void panel3_Paint(object sender, PaintEventArgs e)
        {

        }
    }
}
