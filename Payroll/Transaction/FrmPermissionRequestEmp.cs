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
    public partial class FrmPermissionRequestEmp : Form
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
       

        public FrmPermissionRequestEmp()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_PermissionRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtEntryDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            //TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmPermissionRequestEmp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPermissionForm);
                SW.SWRowHeaderNo(GrdPermissionForm);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Permission Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Permission Form");
                    TxtEmployeeCode.Focus();
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                //FillGrid();
                string val = "";
                val = SW.SWGet_Name("MaxPerDay", "RuleEngineHd", "1", "1");
                if(string.IsNullOrEmpty(val))
                {
                    MaxPerDay = 0;
                }
                else
                {
                    MaxPerDay = Convert.ToInt16(val);
                }
                val = SW.SWGet_Name("MaxPerMinutes", "RuleEngineHd", "1", "1");
                if (string.IsNullOrEmpty(val))
                {
                    MaxPerMinutes = 0;
                }
                else
                {
                    MaxPerMinutes = Convert.ToInt16(val);
                }
                val = SW.SWGet_Name("MaxPerSinglePer", "RuleEngineHd", "1", "1");
                if (string.IsNullOrEmpty(val))
                {
                    MaxPerSinglePer = 0;
                }
                else
                {
                    MaxPerSinglePer = Convert.ToInt16(val);
                }
                TxtFromTime.Focus();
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
                    SW.SetFunctionalrights("User Profile", "User Permission Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Permission Form");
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
                IntIncNo = SW.SWGetMaxCode("Tbl_PermissionRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();

            Double TotalHours = 0.00;

            String[] StrTotalHours = TxtTotHours.Text.Split(':');
            TotalHours = Convert.ToDouble(StrTotalHours[0]) + Math.Round(Convert.ToDouble(StrTotalHours[1]) / 60, 2);

            if (TotalHours < 0)
            {
                MessageBox.Show("Enter Valid Time HH:MM(24 Hrs. Format)", CompanyName);
                TxtToTime.Focus();
                return;
            }

            dt = BL.PermissionForm(TxtRequestNo.Text + '/' + TxtAccountYear.Text, TxtRequestDate.Text, TxtAccountYear.Text,
                TxtRequestNo.Text.Substring(3, 4), TxtEmployeeCode.Text, TxtDesignationCode.Text, TxtLastPermissionDate.Text,
                TxtFromTime.Text, TxtToTime.Text, TxtTotHours.Text, richTxtDescription.Text, MdlAuto.StrUserName,
                Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type, TotalHours, CmbType.Text, TxtEntryDAte.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Permission Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Permission Form");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbType.SelectedIndex = -1;
                CodeGen();
                TxtEmployeeCode.Focus();
                TxtRequestDate.Enabled = true;
                DTP1.Enabled = true;
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Permission Request");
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
                    if (SW.ChkReverseData("This Request", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (MaxPerDay != 0 && StrAction == "Save")
                    {
                        DataTable LastPetmissiondate1 = BL.SelectPermission(TxtRequestDate.Text, "", "", "", FrmView.listvar, "MaxPerCount");
                        if (LastPetmissiondate1.Rows.Count > 0)
                        {
                            if (Convert.ToInt16(LastPetmissiondate1.Rows[0]["PCount"]) >= MaxPerDay)
                            {
                                MessageBox.Show("Maximum Permission Per Month : " + MaxPerDay);
                                return;
                            }
                        }
                    }

                    if (MessageBox.Show("This is " + CmbType.Text + " Permission. Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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
                    SW.SWCntrlsClear(this);
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    CmbType.SelectedIndex = -1;
                    CodeGen();
                    TxtRequestDate.Enabled = true;
                    DTP1.Enabled = true;
                    TxtEmployeeCode.Focus();
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        SW.SetFunctionalrights("User Profile", "User Permission Request");
                        UserProfile();
                    }
                    else
                    {
                        SW.SetFunctionalrights("HR", "Permission Form");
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

        private void TxtFromTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtFromTime);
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

        private void TxtToTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtToTime);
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

        private void TxtFromTime_Validated(object sender, EventArgs e)
        {
            try
            {
               
                    if (TxtFromTime.Text != "")
                    {
                        if (TxtFromTime.Text.Length == 5)
                        {
                            if (TxtToTime.Text != "")
                            {
                                DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                                DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                                TimeSpan TS = DT2 - DT1;
                                TxtTotHours.Text = TS.ToString().Substring(0, 5);
                                if (CmbType.Text == "Personal")
                                {
                                    int hours = (Convert.ToInt16(MaxPerSinglePer) - Convert.ToInt16(MaxPerSinglePer) % 60) / 60;
                                    int minutes = (Convert.ToInt16(MaxPerSinglePer) - hours * 60);

                                    if (MaxPerMinutes != 0)
                                    {
                                        int OldMin = 0;
                                        DataTable LastPetmissiondate1 = BL.SelectPermission(TxtRequestDate.Text, "", "", "", FrmView.listvar, "MaxPerMinutesMonth");
                                        if (LastPetmissiondate1.Rows.Count > 0)
                                        {
                                            OldMin = Convert.ToInt32(LastPetmissiondate1.Rows[0]["TotalHours"]);
                                        }
                                        OldMin = OldMin + Convert.ToInt32(TS.TotalMinutes);
                                        if (OldMin > MaxPerMinutes)
                                        {
                                            MessageBox.Show("Maximum " + MaxPerMinutes + " minutes permission allowed per Month", CompanyName);
                                            TxtToTime.Clear();
                                            TxtTotHours.Clear();
                                            TxtToTime.Focus();
                                            return;
                                        }
                                        if (StrAction == "Update")
                                        {
                                            DataTable LastPetmissiondate2 = BL.SelectPermission(TxtRequestNo.Text, "", "", "", FrmView.listvar, "MaxPerMinutesMonth1");
                                            if (LastPetmissiondate1.Rows.Count > 0)
                                            {
                                                OldMin = OldMin + Convert.ToInt32(TS.TotalMinutes) - Convert.ToInt32(LastPetmissiondate2.Rows[0]["TotalHours"]);
                                            }
                                        }

                                    }

                                    if (MaxPerSinglePer != 0)
                                    {
                                        if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > hours && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > minutes)
                                        {
                                            MessageBox.Show("Maximum " + MaxPerSinglePer + " minutes permission allowed per Request", CompanyName);
                                            TxtToTime.Clear();
                                            TxtTotHours.Clear();
                                            TxtToTime.Focus();
                                        }
                                        else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > hours)
                                        {
                                            MessageBox.Show("Maximum " + MaxPerSinglePer + " minutes permission allowed per Request", CompanyName);
                                            TxtToTime.Clear();
                                            TxtTotHours.Clear();
                                            TxtToTime.Focus();
                                        }
                                    }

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
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Valid Time", CompanyName);
                            TxtTotHours.Clear();
                            TxtFromTime.Clear();
                            TxtFromTime.Focus();
                        }
                    
                }
                else
                {
                    TxtTotHours.Clear();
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

        private void TxtToTime_Validated(object sender, EventArgs e)
        {
            try
            {
               
                    if (TxtFromTime.Text != "")
                    {
                        if (TxtToTime.Text != "")
                        {
                            if (TxtToTime.Text.Length == 5)
                            {
                                DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                                DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                                TimeSpan TS = DT2 - DT1;
                                TxtTotHours.Text = TS.ToString().Substring(0, 5);
                                if (CmbType.Text == "Personal")
                                {
                                    if (MaxPerDay != 0)
                                    {
                                        int OldMin = 0;
                                        DataTable LastPetmissiondate1 = BL.SelectPermission(TxtRequestDate.Text, "", "", "", TxtEmployeeCode.Text, "MaxPerMinutesMonth");
                                        if (LastPetmissiondate1.Rows.Count > 0)
                                        {
                                            if (Convert.ToString(LastPetmissiondate1.Rows[0]["TotalHours"]) != "")
                                            {
                                                OldMin = Convert.ToInt32(LastPetmissiondate1.Rows[0]["TotalHours"]);
                                            }
                                        }
                                        OldMin = OldMin + Convert.ToInt32(TS.TotalMinutes);
                                        if (OldMin > MaxPerDay)
                                        {
                                            MessageBox.Show("Maximum " + MaxPerDay + " minutes permission allowed per Month", CompanyName);
                                            TxtToTime.Clear();
                                            TxtTotHours.Clear();
                                            TxtToTime.Focus();
                                            return;
                                        }
                                        if (StrAction == "Update")
                                        {
                                            DataTable LastPetmissiondate2 = BL.SelectPermission(TxtRequestNo.Text, "", "", "", TxtEmployeeCode.Text, "MaxPerMinutesMonth1");
                                            if (LastPetmissiondate1.Rows.Count > 0)
                                            {
                                                OldMin = OldMin + Convert.ToInt32(TS.TotalMinutes) - Convert.ToInt32(LastPetmissiondate2.Rows[0]["TotalHours"]);
                                            }
                                        }
                                    }

                                    int hours = (Convert.ToInt16(MaxPerSinglePer) - Convert.ToInt16(MaxPerSinglePer) % 60) / 60;
                                    int minutes = (Convert.ToInt16(MaxPerSinglePer) - hours * 60);

                                    if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > hours && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > minutes)
                                    {
                                        MessageBox.Show("Maximum " + MaxPerSinglePer + " minutes permission allowed per Request", CompanyName);
                                        TxtToTime.Clear();
                                        TxtTotHours.Clear();
                                        TxtToTime.Focus();
                                    }
                                    else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > hours)
                                    {
                                        MessageBox.Show("Maximum " + MaxPerSinglePer + " minutes permission allowed per Request", CompanyName);
                                        TxtToTime.Clear();
                                        TxtTotHours.Clear();
                                        TxtToTime.Focus();
                                    }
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
                                }
                            }


                            else
                            {
                                MessageBox.Show("Enter Valid Time", CompanyName);
                                TxtTotHours.Clear();
                                TxtToTime.Clear();
                                TxtToTime.Focus();
                            }
                        
                    }
                }
                else
                {
                    TxtTotHours.Clear();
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
                        StrSql = "Select Distinct RequestNo,RequestDate From Tbl_PermissionRequest where AccountYear='" + MdlAuto.StrAccYear + "'";
                        Where = "where";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct RequestNo,RequestDate From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and AccountYear='" + MdlAuto.StrAccYear + "'";
                    }
                    SW.SWComSearch(StrSql, "PermissionRequestEmp", "RequestNo", "RequestDate", this, "" + Where + "", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Employee":
               //     SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMaster Where WorkingStatus='Active'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "SwapCardNo", "SwapCard No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("Select Distinct SwapCardNo,EmployeeName,EmployeeCode From Tbl_EmployeeMaster Where WorkingStatus='Active'", "Employee", "SwapCardNo", "EmployeeName", this, "where", "SwapCard No", "Employee Name", "Desc", "EmployeeCode", "Employee Code", "", "", "", "", "", "", "", "", "", 0, "");
                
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
                    if (MaxPerDay != 0)
                    {
                        DataTable LastPetmissiondate1 = BL.SelectPermission(TxtRequestDate.Text, "", "", "", FrmView.listvar, "MaxPerCount");
                        if (LastPetmissiondate1.Rows.Count > 0)
                        {
                            if (Convert.ToInt16(LastPetmissiondate1.Rows[0]["PCount"]) >= MaxPerDay)
                            {
                                MessageBox.Show("Maximum Permission Per Month : " + MaxPerDay);
                                return;
                            }
                        }
                    }
                    TxtEmployeeCode.Text = FrmView.ListSubVar1;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                    CmbType.SelectedIndex = 0;
                    DataTable LastPetmissiondate = BL.SelectPermission("", "", "", "", TxtEmployeeCode.Text, "LastReqDate");
                    if (LastPetmissiondate.Rows.Count > 0)
                    {
                        if (LastPetmissiondate.Rows[0][0].ToString() != "" && LastPetmissiondate.Rows[0][0].ToString() != null)
                        {
                            TxtLastPermissionDate.Text = Convert.ToDateTime(LastPetmissiondate.Rows[0][0].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtLastPermissionDate.Text = "";
                        }
                    }
                    else
                    {
                        TxtLastPermissionDate.Text = "";
                    }
                   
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
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtTo.Text.Length == 10)
            //            {
            //                String StrSql = "";
            //                con = SW.SwotConnection();
            //                con.Open();
            //                if (TxtSRequestNo.Text == "")
            //                {
            //                    //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) order by RequestDate Desc";
            //                    dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, "","", "To1");
            //                }
            //                else if (TxtSRequestNo.Text != "")
            //                {
            //                    //StrSql = "Select Distinct RequestNo,RequestDate,FromTime,ToTime From Tbl_PermissionRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and RequestNo='" + TxtSRequestNo.Text + "' order by RequestDate Desc";
            //                    dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, TxtSRequestNo.Text,"", "To2");
            //                }
            //                cmd = new SqlCommand(StrSql, con);
            //                GrdPermissionForm.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdPermissionForm.Rows.Add();
            //                        GrdPermissionForm.Rows[i].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
            //                        GrdPermissionForm.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdPermissionForm.Rows[i].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
            //                        GrdPermissionForm.Rows[i].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();

            //                    }
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
            try
            {
                // 1. Force the grid to empty no matter what
                if (GrdPermissionForm.DataSource != null)
                {
                    GrdPermissionForm.DataSource = null;
                }
                GrdPermissionForm.Rows.Clear();

                // 2. Only proceed if validation is met
                if (TxtFrom.Text != "" && TxtTo.Text.Length == 10)
                {
                    // Call your search logic
                    dt = BL.SelectPermission("", TxtFrom.Text, TxtTo.Text, TxtSRequestNo.Text, "", "To1");

                    if (dt != null && dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            int n = GrdPermissionForm.Rows.Add();
                            GrdPermissionForm.Rows[n].Cells[0].Value = dt.Rows[i]["RequestNo"].ToString();
                            GrdPermissionForm.Rows[n].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdPermissionForm.Rows[n].Cells[2].Value = dt.Rows[i]["FromTime"].ToString();
                            GrdPermissionForm.Rows[n].Cells[3].Value = dt.Rows[i]["ToTime"].ToString();
                            GrdPermissionForm.Rows[n].Cells[4].Value = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdPermissionForm.Rows[n].Cells[5].Value = dt.Rows[i]["EmployeeName"].ToString();
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please ensure dates are entered correctly (DD/MM/YYYY).");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error during clear/search: " + ex.Message);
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
                    FillGridEmployee1();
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
                            SW.SetFunctionalrights("User Profile", "User Permission Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Permission Form");
                        }
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "Select");
                        TpPermissionForm.SelectedTab = Add;
                        TxtEmployeeCode.Focus();
                        TxtEntryDAte.Enabled = false;
                        TxtRequestDate.Enabled = false;
                        DTP1.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdPermissionForm.CurrentCell.ColumnIndex == 7)
                    {
                       // FrmPermissionRequestEmp_Activated("", e);
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User Permission Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Permission Form");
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
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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
                            TxtRequestDate.Enabled = true;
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
            dt = BL.SelectPermission("","","","","", "Fill");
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
            dt = BL.SelectPermission(MdlAuto.StrUserName, "", "", "", "", "FillEmployee");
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
            dt = BL.SelectPermission("", "", "", "", "", "Fill1");
            if (dt.Rows.Count > 0)
            {
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }
        private void FillGridEmployee1()
        {

            DataTable dt = new DataTable();
            dt = BL.SelectPermission(MdlAuto.StrUserName, "", "", "", "", "Fill1Emp");
            if (dt.Rows.Count > 0)
            {
                GrdPermissionForm.AutoGenerateColumns = false;
                GrdPermissionForm.DataSource = dt;
            }
        }

        public void DisplayHtTable(String RequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectPermission(RequestNo,"","","","", Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["RequestNo"].ToString().Split('/');
                    TxtRequestNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());
                    if (SelectDtData.Rows[i]["LastPermissionDate"].ToString() == "" || SelectDtData.Rows[i]["LastPermissionDate"].ToString() == null)
                    {
                        TxtLastPermissionDate.Text = "";
                    }
                    else
                    {
                        TxtLastPermissionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LastPermissionDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    TxtFromTime.Text = SelectDtData.Rows[i]["FromTime"].ToString();
                    TxtToTime.Text = SelectDtData.Rows[i]["ToTime"].ToString();
                    TxtTotHours.Text = SelectDtData.Rows[i]["TotalHours"].ToString();
                    richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString();
                    CmbType.Text = SelectDtData.Rows[i]["PermissionType"].ToString();
                    TxtEntryDAte.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EntryDatenew"].ToString()).ToString("dd/MM/yyyy");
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
                //{
                    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                    {
                        DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                        DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                        TimeSpan TS = DT2 - DT1;
                        TxtTotHours.Text = TS.ToString().Substring(0, 5);
                    }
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
                if (TxtRequestDate.Text == "")
                {
                    MessageBox.Show("Request Date should not be empty");
                    return;
                }
                if (MdlAuto.UserProfileActivated == 0)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
                        if (TxtRequestDate.Text == "")
                        {
                            MessageBox.Show("Request Date should not be empty");
                            return;
                        }
                        if (MdlAuto.UserProfileActivated == 0)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
                    if (TxtRequestDate.Text == "")
                    {
                        MessageBox.Show("Request Date should not be empty");
                        return;
                    }
                    if (MdlAuto.UserProfileActivated == 0)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestEmp");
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
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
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
                        SW.SWDate(keyascii, TxtRequestDate);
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

        private void TxtRequestDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtRequestDate.Text != "")
                {
                    if (TxtRequestDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtRequestDate.Text);
                        TxtRequestDate.Clear();
                        TxtRequestDate.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRequestDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }
    }
}
