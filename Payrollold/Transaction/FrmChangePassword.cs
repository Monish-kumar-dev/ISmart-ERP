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
    public partial class FrmChangePassword : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmChangePassword()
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

        private void FrmChangePassword_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtUserName.Text = MdlAuto.StrUserName;
                TxtOldPassword.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmChangePassword_KeyPress(object sender, KeyPressEventArgs e)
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
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmChangePassword_FormClosing(object sender, FormClosingEventArgs e)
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
                BtnCancel_Click("Cancel", e);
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

        private void TxtOldPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                if (TxtOldPassword.Text.Length > 0)
                {
                    if (_Password.IsMatch(TxtOldPassword.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                        TxtOldPassword.Clear();
                        e.Handled = true;
                    }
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

        private void TxtOldPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtOldPassword.Text != "")
                {
                    String StrDBPassword = "";
                    StrDBPassword = SW.SWGet_Name("Password","Tbl_LoginDetails","UserName",TxtUserName.Text);
                    String OldPassword = "";
                    if (TxtOldPassword.Text != "")
                    {
                        OldPassword = TxtOldPassword.Text;
                        if (StrDBPassword == OldPassword)
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Password", SW.strCompanyName);
                            TxtOldPassword.Clear();
                            TxtOldPassword.Focus();
                        }
                    }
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

        private void TxtNewPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtOldPassword.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtNewPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtNewPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtNewPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Old Password should not be empty", SW.strCompanyName);
                    e.Handled = true;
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

        private void TxtNewPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtNewPassword.Text != "")
                {
                    String NewPassWord = "", OldPassword = "";
                    OldPassword = TxtOldPassword.Text;
                    NewPassWord = TxtNewPassword.Text;
                    if (NewPassWord != OldPassword)
                    {
                    }
                    else
                    {
                        MessageBox.Show("Password Already Exist", SW.strCompanyName);
                        TxtNewPassword.Clear();
                        TxtNewPassword.Focus();
                    }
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

        private void TxtConfirmNewPassword_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtNewPassword.Text != "")
                {
                    System.Text.RegularExpressions.Regex _Password = new System.Text.RegularExpressions.Regex("([a-zA-Z0-9*$])$");
                    if (TxtConfirmNewPassword.Text.Length > 0)
                    {
                        if (_Password.IsMatch(TxtConfirmNewPassword.Text))
                        {

                        }
                        else
                        {
                            MessageBox.Show("Invalid Key Only Allow [a-z][A-Z][0-9][*$]", SW.strCompanyName);
                            TxtConfirmNewPassword.Clear();
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Enter New Password", CompanyName);
                    e.Handled = true;
                    TxtNewPassword.Focus();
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

        private void TxtConfirmNewPassword_Validated(object sender, EventArgs e)
        {
            try
            {
                String NewPassWord = "", NewConfirmPassword = "";
                NewPassWord = TxtNewPassword.Text;
                NewConfirmPassword = TxtConfirmNewPassword.Text;
                if (NewPassWord != "" && NewConfirmPassword != "")
                {
                    if (NewPassWord == NewConfirmPassword)
                    {
                    }
                    else
                    {
                        MessageBox.Show("Confirm New Password Mismatch", SW.strCompanyName);
                        TxtConfirmNewPassword.Clear();
                        TxtConfirmNewPassword.Focus();
                    }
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
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set Password='" + TxtNewPassword.Text + "' Where UserName='" + TxtUserName.Text + "'", con);
                TheReader = cmd.ExecuteReader();
                MessageBox.Show("Password changed successfully", CompanyName);
                SW.SWCntrlsClear(this);
                TxtUserName.Text = MdlAuto.StrUserName;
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                TxtUserName.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
