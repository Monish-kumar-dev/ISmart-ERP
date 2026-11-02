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
    public partial class FrmODRequestEmp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        int MaxPerDay = 0, MaxPerMinutes = 0, MaxPerSinglePer = 0;
        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;


        public FrmODRequestEmp()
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

        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_ODRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtEntryDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //TxtRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            //TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmPermissionRequestEmp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
               
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "OD Request");
                    TxtEmployeeCode.Focus();
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void UserProfile()
        {
            TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);

        }
        private void FrmPermissionRequestEmp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    if (ChkFlag == true)
                    {
                        SW.SWFormKeyPress(this, e.KeyChar);
                    }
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

        private void FrmPermissionRequestEmp_FormClosing(object sender, FormClosingEventArgs e)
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
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "OD Request");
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertPermission(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertPermission(StrFlagtype);
            }
        }

        private void InsertPermission(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_ODRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }

            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text);

            dt = BL.ODRequest(TxtRequestNo.Text + '/' + TxtAccountYear.Text, TxtEntryDAte.Text, Convert.ToString(IntIncNo),TxtAccountYear.Text,
               //  TxtEmployeeCode.Text, 
               Employeecode,
                 TxtDesignationCode.Text, DTP1.Text,
                DTP2.Text, TXtNoofDay.Text, CmbNoonType.Text, CmbNoonTypeTo.Text, richTxtDescription.Text, Type,MdlAuto.StrUserName,
                MdlAuto.StrUserName,Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), CmbType.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "OD Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbType.SelectedIndex = -1;
                CodeGen();
                TxtEmployeeCode.Focus();
                TXtNoofDay.Clear();
                TxtEntryDAte.Enabled = true;
                DTP1.Enabled = true;
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                    UserProfile();
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                    if (SW.ChkReverseData("This Request", "Tbl_ODApproval", "EntryNo", TxtRequestNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                  
                    if (MessageBox.Show(" Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        SW.SetFunctionalrights("User Profile", "User OD Request");
                    }
                    else
                    {
                        SW.SetFunctionalrights("HR", "OD Request ");
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CmbType.SelectedIndex = -1;
                    CodeGen();
                    TxtEntryDAte.Enabled = true;
                    DTP1.Enabled = true;
                    TxtEmployeeCode.Focus();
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

     

        private void richTxtDescription_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                ChkFlag = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void richTxtDescription_Leave(object sender, EventArgs e)
        {
            try
            {
                ChkFlag = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "PermissionRequestEmp":
                    String StrSql = "", Where = "Where";
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "Select Distinct EntryNo,EntryDate From Tbl_ODRequest where AccountYear='" + MdlAuto.StrAccYear + "'";
                        Where = "where";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct EntryNo,EntryDate From Tbl_ODRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and AccountYear='" + MdlAuto.StrAccYear + "'";
                    }
                    SW.SWComSearch(StrSql, "PermissionRequestEmp", "RequestNo", "RequestDate", this, "" + Where + "", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Employee":
                    //SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMaster Where WorkingStatus='Active'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "SwapCardNo", "SwapCard No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("Select Distinct SwapCardNo,EmployeeName From Tbl_EmployeeMaster Where WorkingStatus='Active'", "Employee", "SwapCardNo", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PermissionRequestEmp":
                    TxtSRequestNo.Text = FrmView.listvar;
                    break;

                case "Employee":
                   
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                    CmbType.SelectedIndex = 0;
                 
                    break;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSRequestNo.Text == "")
                            {
                                //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by RequestDate Desc";
                                dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, "","", "From1");
                            }
                            else if (TxtSRequestNo.Text != "")
                            {
                                //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and RequestNo='" + TxtSRequestNo.Text + "' order by RequestDate Desc";
                                dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, TxtSRequestNo.Text,"", "From1");
                            }
                            cmd = new SqlCommand(StrSql, con);
                            GrdPermissionForm.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdPermissionForm.Rows.Add();
                                    GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                                    GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                                    GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt ("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
                    LblSDate.Visible = true;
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    int keyascii = 0;
                    keyascii = Convert.ToInt32(e.KeyChar);
                    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                    {
                        if (SW.SWDateChar(keyascii) != 0)
                        {
                            SW.SWDate(keyascii, TxtTo);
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
                else
                {
                    MessageBox.Show("Enter From Date", SW.strCompanyName);
                    TxtFrom.Focus();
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtFrom.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
                            }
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtTo.Text.Length == 10)
                        {
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSRequestNo.Text == "")
                            {
                                //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by RequestDate Desc";
                                dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, "","", "To1");
                            }
                            else if (TxtSRequestNo.Text != "")
                            {
                                //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and RequestNo='" + TxtSRequestNo.Text + "' order by RequestDate Desc";
                                dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, TxtSRequestNo.Text,"", "To2");
                            }
                            cmd = new SqlCommand(StrSql, con);
                            GrdPermissionForm.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdPermissionForm.Rows.Add();
                                    GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                                    GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                                    GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();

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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void TxtSRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PermissionRequestEmp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text == "")
                    {
                        TxtTo.Text = "";
                    }
                }
                SW.VisibleF1Hlp(TxtSRequestNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PermissionRequestEmp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void TxtSRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PermissionRequestEmp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                    FrmV.ShowDialog(this);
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

        private void TxtSRequestNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSRequestNo.Text != "")
                {
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestNo='" + TxtSRequestNo.Text + "' order by RequestNo Desc";
                        dt = BL.SelectPermission("", "", "", TxtSRequestNo.Text,"", "SRequestNo1");
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestNo='" + TxtSRequestNo.Text + "' and RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  order by RequestNo Desc";
                        dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, TxtSRequestNo.Text,"", "SRequestNo2");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    //GrdPermissionForm.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdPermissionForm.Rows.Add();
                        //    GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                        //    GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                        //    GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                        //    GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();
                        //}
                        GrdPermissionForm.AutoGenerateColumns = false;
                        GrdPermissionForm.DataSource = dt;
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                CodeGen();
                GrdPermissionForm.AutoGenerateColumns = false;
                if (MdlAuto.UserProfileActivated == 1)
                {
                    FillGrid1Employee();
                }
                else
                {
                    FillGrid1();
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

        private void GrdPermissionForm_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdPermissionForm.CurrentCell.ColumnIndex == 6)
                    {
                       // FrmPermissionRequestEmp_Activated("", e);
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User OD Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "OD Request");
                        }
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "Select");
                        TpPermissionForm.SelectedTab = Add;
                        TxtEmployeeCode.Focus();
                        TxtEntryDAte.Enabled = false;
                        //TxtRequestDate.Enabled = false;
                        DTP1.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPermissionForm.CurrentCell.ColumnIndex == 7)
                    {
                       // FrmPermissionRequestEmp_Activated("", e);
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User OD Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "OD Request");
                        }
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Permission", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(GrdPermissionForm.CurrentRow.Cells[3].Value).ToString("yyyy-MM-dd"), "", "", "Attendance") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectPermission(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value),"","","","", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            if (MdlAuto.UserProfileActivated == 1)
                            {
                                FillGridEmployee();
                            }
                            else
                            {
                                FillGrid();
                            }
                            //TxtRequestDate.Enabled = true;
                            DTP1.Enabled = true;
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

        private void GrdPermissionForm_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPermissionForm_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpPermissionForm_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpPermissionForm.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        FillGridEmployee();
                    }
                    else
                    {
                        FillGrid();
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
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

        private void FillGrid()
        {
           // GrdPermissionForm.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectODRequest("", "", "", "", "", "Fill");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdPermissionForm.Rows.Add();
                //    GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                //    GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeCode"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[5].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", GrdPermissionForm.Rows[i].Cells[4].Value.ToString());

                //}
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }
        private void FillGridEmployee()
        {
            // GrdPermissionForm.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectODRequest(MdlAuto.StrUserName, "", "", "", "", "FillEmployee");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdPermissionForm.Rows.Add();
                //    GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                //    GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeCode"].ToString();
                //    GrdPermissionForm.Rows[i].Cells[5].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", GrdPermissionForm.Rows[i].Cells[4].Value.ToString());

                //}
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }
        private void FillGrid1()
        {
           
            DataTable dt = new DataTable();
            dt = BL.SelectODRequest("", "", "", "", "", "Fill1");
            if (dt.Rows.Count > 0)
            {
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }
        private void FillGrid1Employee()
        {

            DataTable dt = new DataTable();
            dt = BL.SelectODRequest(MdlAuto.StrUserName, "", "", "", "", "Fill1Emp");
            if (dt.Rows.Count > 0)
            {
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }
        public void DisplayHtTable(String RequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectODRequest(RequestNo, "", "", "", "", Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["EntryNo"].ToString().Split('/');
                    TxtRequestNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtEntryDAte.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                    //TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeCode.Text = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                   
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());

                    DTP1.Text = SelectDtData.Rows[i]["FromDate"].ToString(); 
                    DTP2.Text = SelectDtData.Rows[i]["ToDate"].ToString(); 
                    TXtNoofDay.Text = SelectDtData.Rows[i]["NoOfDays"].ToString(); 

                    CmbNoonType.Text = SelectDtData.Rows[i]["NoonType"].ToString(); 
                    CmbNoonTypeTo.Text = SelectDtData.Rows[i]["NoonTypeTo"].ToString(); 
                    richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString(); 
                    CmbType.Text = SelectDtData.Rows[i]["OType"].ToString(); 
                }
            }
        }

        private void FrmPermissionRequestEmp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Permission Form", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Permission Form", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //con = SW.SwotConnection();

                //dt = BL.SelectPermission("", "", "", "", TxtEmployeeCode.Text, "CmbSelectedIndexChanged");
                ////string _sql = "select count(*) Counts from ViwPermiossionDet where EmployeeCode='" + EmployeeCode + "' and Month(RequestDate)=Month(GetDate()) And PermissionType='Personal'";               
                ////cmd = new SqlCommand(_sql, con);
                //int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());  
                //Double Count = 0;
                //if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Permission Count") == "")
                //{
                //    Count = 0;
                //}
                //else
                //{
                //    Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                //}
                //if (CmbType.Text == "Personal")
                //{
                //    if (_Counts >= Count)
                //    {
                //        MessageBox.Show("Maximum " + Count + " Permission allowed per month", CompanyName);
                //        CmbType.SelectedIndex = -1;
                //        this.Close();
                //    }
                //}
                //if (CmbType.Text == "Personal")
                //{
                //    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                //    {
                //        if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                //        {
                //            TxtTotHours.Text = "02:00";
                //        }
                //        else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) == 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                //        {
                //            TxtTotHours.Text = "01:00";
                //        }
                //    }
                //}
                //else
                //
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtEntryDAte.Text == "")
                {
                    MessageBox.Show("Entry Date should not be empty");
                    return;
                }
                if (MdlAuto.UserProfileActivated == 0)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                    FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
                        if (TxtEntryDAte.Text == "")
                        {
                            MessageBox.Show("Entry Date should not be empty");
                            return;
                        }
                        if (MdlAuto.UserProfileActivated == 0)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtEntryDAte.Text == "")
                    {
                        MessageBox.Show("Entry Date should not be empty");
                        return;
                    }
                    if (MdlAuto.UserProfileActivated == 0)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                        FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestDate_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtRequestDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtEntryDAte);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbNoonTypeTo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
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

        private void CmbNoonTypeTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbNoonTypeTo_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (DTP1.Text != "" && DTP2.Text != "")
                {
                    if (DTP1.Text.Length == 10 && DTP2.Text.Length == 10)
                    {

                        //DataTable DtDataBetween = new DataTable();
                        //DataTable DtDataBetween1 = new DataTable();
                        //DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        //DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        //if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)  //Inbetween Dates Is true///
                        //{
                            ///calcute the No of Days///
                            DateTime date = new DateTime();
                            DateTime date2 = new DateTime();
                            date = Convert.ToDateTime(DTP1.Text);
                            date2 = Convert.ToDateTime(DTP2.Text);

                            List<DateTime> GetallDates = new List<DateTime>();

                            int starting = date.Day;
                            int ending = date2.Day;
                            for (DateTime i = date; i <= date2; i = i.AddDays(1))
                            {
                                GetallDates.Add(i);
                            }
                            Double DayCount = GetallDates.Count;
                            if (CmbNoonType.Text == "AN")
                            {
                                DayCount = DayCount - 0.5;
                            }
                            if (CmbNoonTypeTo.Text == "FN")
                            {
                                DayCount = DayCount - 0.5;
                            }
                            TXtNoofDay.Text = DayCount.ToString();
                            ////end----
                        //}
                        //else
                        //{
                        //    DataTable DtData = new DataTable();
                        //    DtData = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                        //    if (DtData.Rows.Count > 0)
                        //    {
                        //        TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        //    }
                        //    else
                        //    {
                        //        TXtNoofDay.Text = "0";
                        //    }
                        //}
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

        private void DTP1_Leave(object sender, EventArgs e)
        {
          
        
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP2_Leave(object sender, EventArgs e)
        {
            DateTime date = new DateTime();
            DateTime date2 = new DateTime();

            date = Convert.ToDateTime(DTP1.Text);
            date2 = Convert.ToDateTime(DTP2.Text);
            DataTable dt = new DataTable();
            dt = BL.SelectODRequest(TxtEmployeeCode.Text, Convert.ToString(date), Convert.ToString(date2), "", "", "SelectDate");
            if (dt.Rows.Count > 0)
            {

                List<DateTime> GetallDates = new List<DateTime>();

                int starting = date.Day;
                int ending = date2.Day;
                for (DateTime i = date; i <= date2; i = i.AddDays(1))
                {
                    GetallDates.Add(i);
                }
                for (int k = 0; k < dt.Rows.Count; k++)
                {

                    if (date == Convert.ToDateTime(dt.Rows[k]["FromDate"].ToString()))
                    {
                        MessageBox.Show("This FromDate Already Exist", CompanyName);
                        DTP1.Focus();
                        return;
                    }
                    else if (date == Convert.ToDateTime(dt.Rows[k]["ToDate"].ToString()))
                    {
                        MessageBox.Show("This FromDate Already Exist", CompanyName);
                        DTP1.Focus();
                        return;
                    }
                    else if (date2 == Convert.ToDateTime(dt.Rows[k]["FromDate"].ToString()))
                    {
                        MessageBox.Show("This ToDate Already Exist", CompanyName);
                        DTP2.Focus();
                        return;
                    }
                    else if (date2 == Convert.ToDateTime(dt.Rows[k]["ToDate"].ToString()))
                    {
                        MessageBox.Show("This ToDate Already Exist", CompanyName);
                        DTP2.Focus();
                        return;
                    }


                }
               
            }
        }

    }
}
