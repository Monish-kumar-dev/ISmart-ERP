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
    public partial class FrmChangePasswordNew : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String StrAction, StrErrorResult, StrFlagtype;

        public FrmChangePasswordNew()
        {
            InitializeComponent();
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

        private void BtnChange_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Change";
                 if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to" +" "+ StrAction + " "+"the Password?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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
        public void ChangeRecord(String StrAction)
        {
            //String StrFlagtype = "";
             if (StrAction == "Change")
            {
                StrFlagtype = "Update";
                InsertChangePassword(StrFlagtype);
            }
        }

        private void InsertChangePassword(String Type)
        {
            if (Type == "Update")
            {
                String Encrypt = SW.EncryptPwd(TxtNewPassword.Text);
                dt = BL.ChangePassword(Encrypt, MdlAuto.StrLoginEmployeeCode, SWOT_MFG.MdlAuto.StrUserName, "Change");
                
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("Changed Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    TxtOldPassword.Clear();
                    TxtNewPassword.Clear();
                    TxtConfirmPassword.Clear();
                    StrAction = "Change";
                    SW.SWFormButtonStatus(this, "Change");
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        this.Hide();
                    }

                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
        }


        private void BtnClose_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    //SW.SWCntrlsClear(this);
                    TxtOldPassword.Clear();
                    TxtNewPassword.Clear();
                    TxtConfirmPassword.Clear();
                    //StrAction = "Change";
                    TxtOldPassword.Focus();
             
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

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void TxtOldPassword_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtNewPassword_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtConfirmPassword_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void FrmChangePasswordNew_Load(object sender, EventArgs e)
        {
            try
            {

                SW.SWFormColor(this);
                TxtOldPassword.Focus();
                if (MdlAuto.UserProfileActivated == 1)
                {
                    Btncl.Visible = true;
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
            string s = SW.SWGet_NameTwo("Password", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName,"EmployeeCode",MdlAuto.StrLoginEmployeeCode);
            String DecryptPass = SW.DecryptPwd(s);

            if (TxtOldPassword.Text != DecryptPass)
            {
                lblInvalid.Visible = true;
                lblInvalid.Text = "Invalid Old Password";
                TxtOldPassword.Text = "";
              
                
            }
            

        }
       
        private void TxtConfirmPassword_Validated(object sender, EventArgs e)
        {
            if (TxtConfirmPassword.Text != TxtNewPassword.Text)
            { 
                lblInvalid.Visible = true;
                lblInvalid.Text = "Passwords does not match";
                TxtNewPassword.Text = "";
                TxtConfirmPassword.Text = "";

            }
            
        }

        private void TxtOldPassword_Click(object sender, EventArgs e)
        {
            lblInvalid.Visible = false;
        }

        private void TxtConfirmPassword_Click(object sender, EventArgs e)
        {
            
        }

        private void TxtNewPassword_Click(object sender, EventArgs e)
        {
            lblInvalid.Visible = false;
        }

        private void FrmChangePasswordNew_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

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

        private void FrmChangePasswordNew_FormClosing(object sender, FormClosingEventArgs e)
        {
            //SW.SWCallSave(this, "EXIT");
            //Environment.Exit(0);
        }

        private void Btncl_Click(object sender, EventArgs e)
        {
            this.Hide();
        }
    }
}
