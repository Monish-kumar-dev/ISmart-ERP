using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmResetPasswrd : Form
    {
        SWOTCommon SW = new SWOTCommon();
        BusinessRule BR = new BusinessRule();
        Blayer BL = new Blayer();     
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();

        public FrmResetPasswrd()
        {
            InitializeComponent();
        }

        private void Frmresetpasswrd_Load(object sender, EventArgs e)
        {
            if (MdlAuto.UserProfileActivated == 1)
            {
                SW.SetFunctionalrights("User Profile", "User ResetPassword");
            }
            else
            {
                SW.SetFunctionalrights("Admin", "ResetPassword");
            }
            txtusername.Text = MdlAuto.StrUserName;
            //btnupdate.Text = "&Submit";

        }

        private void txtoldpasswrd_Leave(object sender, EventArgs e)
        {
            string s = SW.SWGet_Name("Password", "tbl_logindetails", "UserName", txtusername.Text);
            string descpwd = BR.DecryptData("SWOTMAYA", s);
            if (descpwd != txtoldpasswrd.Text)
            {
                MessageBox.Show("Password Mismatch");
                txtoldpasswrd.Clear();
                txtoldpasswrd.Focus();
            }
        }

        private void btncancel_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User ResetPassword");
                }
                else
                {
                    SW.SetFunctionalrights("Admin", "ResetPassword");
                }
                StrAction = "Cancel";
                txtusername.Clear();
                txtoldpasswrd.Clear();
                txtnew.Clear();
                txtconfirm.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {

                if (btnupdate.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);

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
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertPassword(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertPassword(StrFlagtype);
            }
        }
        private void InsertPassword(string Flagtype)
        {
            DataTable dt = new DataTable();
            DataTable DtAllocate = new DataTable();
            string descpwd = BR.EncryptData("SWOTMAYA", txtnew.Text);
            dt = BL.InsertPassword(txtusername.Text, txtoldpasswrd.Text, descpwd, txtconfirm.Text, Flagtype);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User ResetPassword");
                }
                else
                {
                    SW.SetFunctionalrights("Admin", "ResetPassword");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtoldpasswrd.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void txtconfirm_Leave(object sender, EventArgs e)
        {
            if (txtnew.Text != txtconfirm.Text)
            {
                MessageBox.Show("Incorrect Password");
                txtconfirm.Clear();
                txtconfirm.Focus();
            }
        }
       


    }
}
