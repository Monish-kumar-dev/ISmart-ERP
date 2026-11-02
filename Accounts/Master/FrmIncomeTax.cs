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
    public partial class FrmIncomeTax : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        DataSet dsnew = new DataSet();
        DataTable dt = new DataTable();

        SqlConnection con;
       

        public FrmIncomeTax()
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

        private void FrmIncomeTax_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SetFunctionalrights("Accounts", "Income Tax");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillData();
                TxtAccountingYear.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void FillData()
        {
            int Count = 0;
            Count = SW.ChkRecordsOne("Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text);
            if (Count > 0)
            {
                con = SW.SwotConnection();
                DataTable dtF = new DataTable();
                dtF = BL.SelectIncomeTax(TxtAccountingYear.Text);
                TxtAccountingYear.Text = MdlAuto.StrAccYear;
                TxtExemption.Text = (dtF.Rows[0]["Exemption"].ToString());
                TxtSlap1From.Text = (dtF.Rows[0]["Slap1From"].ToString());
                TxtSlap1To.Text = (dtF.Rows[0]["Slap1To"].ToString());
                TxtSlap1Per.Text = (dtF.Rows[0]["Slap1Per"].ToString());
                TxtSlap2From.Text = (dtF.Rows[0]["Slap2From"].ToString());
                TxtSlap2To.Text = (dtF.Rows[0]["Slap2To"].ToString());
                TxtSlap2Per.Text = (dtF.Rows[0]["Slap2Per"].ToString());
                TxtSlap3From.Text = (dtF.Rows[0]["Slap3From"].ToString());
                TxtSlap3To.Text = (dtF.Rows[0]["Slap3To"].ToString());
                TxtSlap3Per.Text = (dtF.Rows[0]["Slap3Per"].ToString());

                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Income Tax", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Income Tax", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
            }
            else
            {
                TxtAccountingYear.Text = MdlAuto.StrAccYear;
            }
        }

        private void FrmIncomeTax_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmIncomeTax_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Accounts", "Income Tax");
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Accounts", "Income Tax");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtAccountingYear.Text = MdlAuto.StrAccYear;
                    FillData();
                    TxtExemption.Focus();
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
                InsertIncomeTaxMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertIncomeTaxMaster(StrFlagtype);
            }
        }

        private void InsertIncomeTaxMaster(String Type)
        {
            dt.Rows.Clear();

            if (TxtExemption.Text == "") TxtExemption.Text = "0.00";
            if (TxtSlap1From.Text == "") TxtSlap1From.Text = "0.00";
            if (TxtSlap1To.Text == "") TxtSlap1To.Text = "0.00";
            if (TxtSlap1Per.Text == "") TxtSlap1Per.Text = "0.00";
            if (TxtSlap2From.Text == "") TxtSlap2From.Text = "0.00";
            if (TxtSlap2To.Text == "") TxtSlap2To.Text = "0.00";
            if (TxtSlap2Per.Text == "") TxtSlap2Per.Text = "0.00";
            if (TxtSlap3From.Text == "") TxtSlap3From.Text = "0.00";
            if (TxtSlap3To.Text == "") TxtSlap3To.Text = "0.00";
            if (TxtSlap3Per.Text == "") TxtSlap3Per.Text = "0.00";

            dt = BL.IncomeTaxMaster(Type, TxtAccountingYear.Text, Convert.ToDouble(TxtExemption.Text), Convert.ToDouble(TxtSlap1From.Text),
                Convert.ToDouble(TxtSlap1To.Text), Convert.ToDouble(TxtSlap1Per.Text), Convert.ToDouble(TxtSlap2From.Text),
                Convert.ToDouble(TxtSlap2To.Text), Convert.ToDouble(TxtSlap2Per.Text), Convert.ToDouble(TxtSlap3From.Text),
                Convert.ToDouble(TxtSlap3To.Text), Convert.ToDouble(TxtSlap3Per.Text), SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")));

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Income Tax");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAccountingYear.Text = MdlAuto.StrAccYear;
                FillData();
                TxtExemption.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TxtExemption_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtExemption.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap1From_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap1From.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap2From_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap2From.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap3From_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap3From.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap1To_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap1To.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap2To_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap2To.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap3To_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap3To.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlap1Per_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap1Per.Text, e);
                if (TxtSlap1Per.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSlap1Per.Text)))
                    {
                        TxtSlap1Per.Text = "0.00";
                        TxtSlap1Per.Focus();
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

        private void TxtSlap2Per_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap2Per.Text, e);
                if (TxtSlap2Per.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSlap2Per.Text)))
                    {
                        TxtSlap2Per.Text = "0.00";
                        TxtSlap2Per.Focus();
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

        private void TxtSlap3Per_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSlap3Per.Text, e);
                if (TxtSlap3Per.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtSlap3Per.Text)))
                    {
                        TxtSlap3Per.Text = "0.00";
                        TxtSlap3Per.Focus();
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

        private void TxtExemption_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtExemption.Text != "" && TxtExemption.Text != "0.00")
                {
                    if (TxtSlap1From.Text != "" && TxtSlap1From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtExemption.Text) >= Convert.ToDouble(TxtSlap1From.Text))
                        {
                            MessageBox.Show("Exemption Amount should not be greater then or equal to Slap 1 Amount", CompanyName);
                            TxtExemption.Text = "0.00";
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

        private void TxtSlap1From_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap1From.Text != "" && TxtSlap1From.Text != "0.00")
                {
                    if (TxtSlap1To.Text != "" && TxtSlap1To.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap1From.Text) >= Convert.ToDouble(TxtSlap1To.Text))
                        {
                            MessageBox.Show("Slap 1 from Amount should not be greater then or equal to Slap 1 to Amount", CompanyName);
                            TxtSlap1From.Text = "0.00";
                        }
                    }
                    if (TxtExemption.Text != "" && TxtExemption.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtExemption.Text) >= Convert.ToDouble(TxtSlap1From.Text))
                        {
                            MessageBox.Show("Slap 1 from Amount should not be Less then or equal to Exemption Amount", CompanyName);
                            TxtSlap1From.Text = "0.00";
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

        private void TxtSlap1To_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap1To.Text != "" && TxtSlap1To.Text != "0.00")
                {
                    if (TxtSlap2From.Text != "" && TxtSlap2From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap1To.Text) >= Convert.ToDouble(TxtSlap2From.Text))
                        {
                            MessageBox.Show("Slap 1 to Amount should not be greater then or equal to Slap 2 from Amount", CompanyName);
                            TxtSlap1To.Text = "0.00";
                        }
                    }
                    if (TxtSlap1From.Text != "" && TxtSlap1From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap1From.Text) >= Convert.ToDouble(TxtSlap1To.Text))
                        {
                            MessageBox.Show("Slap 1 to Amount should not be less then or equal to Slap 1 from Amount", CompanyName);
                            TxtSlap1To.Text = "0.00";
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

        private void TxtSlap2From_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap2From.Text != "" && TxtSlap2From.Text != "0.00")
                {
                    if (TxtSlap2To.Text != "" && TxtSlap2To.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap2From.Text) >= Convert.ToDouble(TxtSlap2To.Text))
                        {
                            MessageBox.Show("Slap 2 from Amount should not be greater then or equal to Slap 2 to Amount", CompanyName);
                            TxtSlap2From.Text = "0.00";
                        }
                    }
                    if (TxtSlap1To.Text != "" && TxtSlap1To.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap1To.Text) >= Convert.ToDouble(TxtSlap2From.Text))
                        {
                            MessageBox.Show("Slap 2 from Amount should not be Less then or equal to Slap 1 to Amount", CompanyName);
                            TxtSlap2From.Text = "0.00";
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

        private void TxtSlap2To_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap2To.Text != "" && TxtSlap2To.Text != "0.00")
                {
                    if (TxtSlap3From.Text != "" && TxtSlap3From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap2To.Text) >= Convert.ToDouble(TxtSlap3From.Text))
                        {
                            MessageBox.Show("Slap 2 to Amount should not be greater then or equal to Slap 3 from Amount", CompanyName);
                            TxtSlap2To.Text = "0.00";
                        }
                    }
                    if (TxtSlap2From.Text != "" && TxtSlap2From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap2From.Text) >= Convert.ToDouble(TxtSlap2To.Text))
                        {
                            MessageBox.Show("Slap 2 to Amount should not be less then or equal to Slap 2 from Amount", CompanyName);
                            TxtSlap2To.Text = "0.00";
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

        private void TxtSlap3From_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap3From.Text != "" && TxtSlap3From.Text != "0.00")
                {
                    if (TxtSlap3To.Text != "" && TxtSlap3To.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap3From.Text) >= Convert.ToDouble(TxtSlap3To.Text))
                        {
                            MessageBox.Show("Slap 3 from Amount should not be greater then or equal to Slap 3 to Amount", CompanyName);
                            TxtSlap3From.Text = "0.00";
                        }
                    }
                    if (TxtSlap2To.Text != "" && TxtSlap2To.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap2To.Text) >= Convert.ToDouble(TxtSlap3From.Text))
                        {
                            MessageBox.Show("Slap 3 from Amount should not be Less then or equal to Slap 2 to Amount", CompanyName);
                            TxtSlap3From.Text = "0.00";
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

        private void TxtSlap3To_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlap3To.Text != "" && TxtSlap3To.Text != "0.00")
                {
                    if (TxtSlap3From.Text != "" && TxtSlap3From.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtSlap3From.Text) >= Convert.ToDouble(TxtSlap3To.Text))
                        {
                            MessageBox.Show("Slap 3 to Amount should not be less then or equal to Slap 3 from Amount", CompanyName);
                            TxtSlap3To.Text = "0.00";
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

        private void FrmIncomeTax_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Income Tax", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Income Tax", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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
    }
}
