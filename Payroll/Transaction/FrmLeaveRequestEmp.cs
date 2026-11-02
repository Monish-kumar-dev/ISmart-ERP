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
    public partial class FrmLeaveRequestEmp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew sw = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        String Gender;
        
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        int Count = 0;

        DataTable MainDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmLeaveRequestEmp()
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
            DateTime dt = DateTime.Now;
            IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtLeaveReqNo.Text = "LVE" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtLeaveReqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            cmbmonth.Text= DateTime.Now.ToString("MMM");
            Txtyear.Text = DateTime.Now.ToString("yyyy");
            //TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmLeaveRequestEmp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

                SW.SWGridColor(GrdLeaveRequest);
                SW.SWGridColor(GrdLeave);
                SW.SWRowHeaderNo(GrdLeave);
            //    SW.SWRowHeaderNo(GrdLeaveRequest);
                SW.SWRowHeaderNo(GrdBWDates);
                SW.SWGridColor(GrdBWDates);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Leave Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Leave Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                if (Gender == "Male")
                {
                    CmbLeaveType.Items.Remove("Maternity Leave");
                }

                //MainDt = GetData();
                //CmbPageSize.SelectedIndex = 0;
                //TxtPageNo.Text = "1";
                //CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));

                FillGrid();
                if (MdlAuto.UserProfileActivated == 1)
                {
                    UserProfile();
                }
                else
                {
                    TxtEmployeeCode.Focus();
                }
                monthCalendar1.TrailingForeColor = System.Drawing.Color.Yellow;
                monthCalendar1.TitleForeColor = System.Drawing.Color.Red;
                monthCalendar1.ForeColor = System.Drawing.Color.Blue;
                fillleaveInfo1();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveRequestEmp_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLeaveRequestEmp_FormClosing(object sender, FormClosingEventArgs e)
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
                    SW.SetFunctionalrights("User Profile", "User Leave Request");
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Leave Request");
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
                InsertLeaveRequest(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLeaveRequest(StrFlagtype);
            }
        }

        private void InsertLeaveRequest(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtLeaveReqNo.Text = "LVE" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();

            DataRow drow = null;
            DataTable DataAllocate = new DataTable();
            DataTable data = new DataTable();

            data.Columns.Add(new DataColumn("LeaveRequestNo", typeof(string)));
            data.Columns.Add(new DataColumn("NoonType", typeof(string)));
            data.Columns.Add(new DataColumn("Date", typeof(string)));
            data.Columns.Add(new DataColumn("TypeOfLeave", typeof(string)));
            data.Columns.Add(new DataColumn("LeaveFormat", typeof(string)));
            data.Columns.Add(new DataColumn("leavebalance", typeof(string)));
            data.Columns.Add(new DataColumn("SINO", typeof(int)));
            data.Columns.Add(new DataColumn("CompoffDate", typeof(string)));

            for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
            {
                drow = data.NewRow();
                drow["LeaveRequestNo"] = TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text;
                drow["Date"] = GrdBWDates.Rows[i].Cells[0].Value;
                drow["NoonType"] = Convert.ToString(GrdBWDates.Rows[i].Cells[4].Value);
                drow["TypeOfLeave"] = GrdBWDates.Rows[i].Cells[1].Value;
                drow["LeaveFormat"] = GrdBWDates.Rows[i].Cells[2].Value;
                drow["leavebalance"] = GrdBWDates.Rows[i].Cells[3].Value;
                drow["CompoffDate"] = GrdBWDates.Rows[i].Cells[6].Value;
                drow["SINO"] = i + 1;
                data.Rows.Add(drow);
                DataAllocate = data;
            }

            String SpecialLeave = "0", AdvanceLeave = "0";
            if (ChkSpecialLeave.Checked == true)
            {
                SpecialLeave = "1";
            }
            else
            {
                SpecialLeave = "0";
            }
            if (ChkAdvanceLeave.Checked == true)
            {
                AdvanceLeave = "1";
            }
            else
            {
                AdvanceLeave = "0";
            }
            int month = 0;
            month = cmbmonth.SelectedIndex + 1;

            dt = BL.LeaveRequest(TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text, TxtLeaveReqDate.Text, TxtLeaveReqNo.Text.Substring(3, 4),
                TxtAccountYear.Text, TxtEmployeeCode.Text, CmbLeaveType.Text, TxtBalanceLeave.Text, TxtLeaveFrom.Text, TxtLeaveTo.Text,
                TxtSubject.Text, richTxtDescription.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), cmboptionalleave.Text,
                Type, TXtNoofDay.Text, CmbNoonType.Text, CmbNoonTypeTo.Text, SpecialLeave, AdvanceLeave, TxtCl.Text, TxtSl.Text, TxtEl.Text, TxtCo.Text, month,
                Txtyear.Text,DataAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdBWDates.Rows.Clear();
                TxtLeaveFrom.Clear();
                SW.SWCntrlsClear(this);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User Leave Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Leave Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEmployeeCode.Clear();
                if (MdlAuto.UserProfileActivated == 1)
                {
                    UserProfile();
                }
                CodeGen();
                TxtEmployeeCode.Focus();
                GrdLeave.Rows.Clear();
                GridTrade.Rows = 1;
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
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    cmboptionalleave.Tag = "D Leave Date";
                }
                else
                {
                    cmboptionalleave.Tag = "";
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (SW.ChkReverseData("This Request", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdBWDates))
                    {

                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (CheckRepeated() == false)
                            {
                                return;
                            }
                        }
                        CalTotalLeaveDay();
                        //if (CheckCovalidate() == true)
                        //{
                        //    MessageBox.Show("Leave Type CO Must have Comp-off Date");
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void UserProfile()
        {
            TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            //LeaveTypeCal();
        }

        private void LeaveTypeCal()
        {
            Gender = SW.SWGet_Name("Gender", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            String Cl = SW.SWGet_NameTwo("leavebalance", "viwleavetypes", "EmployeeCode", TxtEmployeeCode.Text, "LeaveType", "CL");
            String Sl = SW.SWGet_NameTwo("leavebalance", "viwleavetypes", "EmployeeCode", TxtEmployeeCode.Text, "LeaveType", "SL");
            String EL = SW.SWGet_NameTwo("leavebalance", "viwleavetypes", "EmployeeCode", TxtEmployeeCode.Text, "LeaveType", "EL");
            if (Cl == "")
            {
                Cl = "0";
            }
            if (Sl == "")
            {
                Sl = "0";
            }
            if (EL == "")
            {
                EL = "0";
            }
            DataTable dtL2 = BL.SelectLeaveReport("", "BtnProcess", "", "", "");
            if (dtL2.Rows.Count > 0)
            {
                for (int i = 0; i < dtL2.Rows.Count; i++)
                {
                    if (dtL2.Rows[i]["ShortName"].ToString() == "CL")
                    {
                        double s = Convert.ToDouble(Cl) + Convert.ToDouble(dtL2.Rows[i]["MaximumLeaves"].ToString());
                        TxtCl.Text = s.ToString();
                        TxtCL1.Text = s.ToString();
                    }
                    else if (dtL2.Rows[i]["ShortName"].ToString() == "SL")
                    {
                        double t = Convert.ToDouble(Cl) + Convert.ToDouble(dtL2.Rows[i]["MaximumLeaves"].ToString());
                        TxtSl.Text = t.ToString();
                        txtSL1.Text = t.ToString();
                    }
                    else if (dtL2.Rows[i]["ShortName"].ToString() == "EL")
                    {
                        double u = Convert.ToDouble(EL) + Convert.ToDouble(dtL2.Rows[i]["MaximumLeaves"].ToString());
                        TxtEl.Text = u.ToString();
                        txtEL1.Text = u.ToString();
                    }
                }
            }
            else
            {
                TxtCl.Text ="0";
                TxtCL1.Text = "0";
                TxtSl.Text = "0";
                txtSL1.Text = "0";
                TxtEl.Text = "0";
                txtEL1.Text = "0";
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
                        SW.SetFunctionalrights("User Profile", "User Leave Request");
                    }
                    else
                    {
                        SW.SetFunctionalrights("HR", "Leave Request");
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdBWDates.Rows.Clear();
                    TxtLeaveFrom.Clear();
                    TxtLeaveTo.Clear();
                    TxtLeaveReqNo.Clear();
                    TxtLeaveReqDate.Clear();
                
                    SW.SWCntrlsClear(this);
                    //TxtEmployeeCode.Clear();
                    //TxtEmployeeName.Clear();
                   
                
                    StrAction = "Save";
                    CodeGen();
                    TxtEmployeeCode.Focus();
                    CmbLeaveType.SelectedIndex = -1;
                    GrdLeave.Rows.Clear();
                    GridTrade.Rows = 1;
                    TxtEmployeeCode.Clear();
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        UserProfile();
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

        private void CmbLeaveType_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbLeaveType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtLeaveFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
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

        private void TxtLeaveFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtLeaveFrom);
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

        private void TxtLeaveFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtLeaveFrom.Text);
                        TxtLeaveFrom.Clear();
                        TxtLeaveFrom.Focus();
                    }
                    else
                    {
                        TxtLeaveTo.Clear();
                        if (TxtLeaveTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                            {
                                TxtLeaveFrom.Text = "";
                                TxtLeaveFrom.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveTo.Text != "")
                    {
                        TxtLeaveTo.Clear();
                        CmbNoonType.SelectedIndex = 0;
                        TXtNoofDay.Clear();
                        GrdBWDates.Rows.Clear();

                    }
                    if (TxtLeaveTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                        {
                            TxtLeaveFrom.Text = "";
                            TxtLeaveFrom.Focus();
                        }
                    }
                }

                //if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                //{
                //    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                //    {
                //        DataTable DtData = new DataTable();
                //        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                //        if (DtData.Rows.Count > 0)
                //        {
                //            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                //        }
                //        else
                //        {
                //            TXtNoofDay.Text = "0";
                //        }
                //    }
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

        private void TxtLeaveTo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, LblDate, 1);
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

        private void TxtLeaveTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtLeaveTo);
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

        private void TxtLeaveTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtLeaveTo.Text);
                        TxtLeaveTo.Clear();
                        TxtLeaveTo.Focus();
                    }
                    else
                    {
                        if (TxtLeaveFrom.Text != "")
                        {
                            if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                            {
                                TxtLeaveTo.Text = "";
                                TxtLeaveTo.Focus();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text != "")
                    {
                        if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                        {
                            TxtLeaveTo.Text = "";
                            TxtLeaveTo.Focus();
                        }
                    }
                }
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtDataBetween = new DataTable();
                        DataTable DtDataBetween1 = new DataTable();
                        DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)  //Inbetween Dates Is true///
                        {
                            ///calcute the No of Days///
                            DateTime date = new DateTime();
                            DateTime date2 = new DateTime();
                             date = Convert.ToDateTime(TxtLeaveFrom.Text);
                             date2 = Convert.ToDateTime(TxtLeaveTo.Text);
                     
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
                        }
                        else   //// inbetween Is false////
                        {
                            DataTable DtData = new DataTable();
                            DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                            if (DtData.Rows.Count > 0)
                            {
                                TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                            }
                            else
                            {
                                TXtNoofDay.Text = "0";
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LeaveRequestEmp":
                    String StrSql = "";
                    if (TxtTo.Text == "" && CmbSLeaveType.Text == "")
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and a.Employeecode='"+MdlAuto.StrLoginEmployeeCode+"'";
                        }
                        else
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode";
                        }
                      
                    }
                    else if (TxtTo.Text == "" && CmbSLeaveType.Text != "")
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and a.LeaveType='" + CmbSLeaveType.Text + "' and  a.Employeecode='" + MdlAuto.StrLoginEmployeeCode + "'";
                        }
                        else
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and a.LeaveType='" + CmbSLeaveType.Text + "'";
                        }

                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text == "")
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and  a.Employeecode='" + MdlAuto.StrLoginEmployeeCode + "'";
                        }
                        else
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        }
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text != "")
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and  a.Employeecode='" + MdlAuto.StrLoginEmployeeCode + "'";
                        }
                        else
                        {
                            StrSql = "Select a.LeaveRequestNo,a.LeaveRequestDate,a.EmployeeCode,b.EmployeeName,c.DepartmentName,d.DesignationName From Tbl_LeaveRequest a,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d Where a.Employeecode=b.Employeecode and b.DepartmentCode=c.DepartmentCode and b.DesignationCode=d.DesignationCode and LeaveType='" + CmbSLeaveType.Text + "' and LeaveRequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        }
                    }
                    SW.SWComSearch(StrSql, "LeaveRequestEmp", "a.LeaveRequestNo", "a.LeaveRequestDate", this, "Where", "Leave Request No", "Leave Request Date", "Desc", "a.EmployeeCode", "Employee Code", "b.EmployeeName", "Employee Name", "c.DepartmentName", "Department Name", "d.DesignationName", "Designation Name", "", "", "", 0, "");
                    break;

                case "Employee":
                    TxtCl.Clear();
                    TxtSl.Clear();
                  //  SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMaster Where WorkingStatus='Active' and employeetype<>'CONTRACT'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "SwapCardNo", "SwapCard No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("Select Distinct SwapCardNo,EmployeeName From Tbl_EmployeeMaster Where WorkingStatus='Active' and employeetype<>'CONTRACT'", "Employee", "SwapCardNo", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                  
                    break;

                case "Comp":
                    if (GrdBWDates.CurrentRow.Cells[1].Value.ToString() == "CO")
                    {
                        DataTable Dt = new DataTable();
                        Dt = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", "", "GetCoCallsearch");
                        SW.SWComSearch("select distinct Date,ifhalfDay from Tbl_GetCOCallsearch", "Comp", "Date", "ifhalfDay", this, "", "Co Date", "Day", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        GrdBWDates.CurrentRow.Cells[6].ReadOnly = true;
                    }
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LeaveRequestEmp":
                    TxtSLeaveReuestNo.Text = FrmView.listvar;
                    break;

                case "Employee":
                    GrdBWDates.Rows.Clear();
                    TxtLeaveFrom.Clear();
                    TxtLeaveTo.Clear();
                    CmbNoonType.SelectedIndex = -1;
                    CmbNoonTypeTo.SelectedIndex = -1;
                    TXtNoofDay.Clear();
                  //  cmboptionalleave.SelectedIndex = 1;
                    TxtCL1.Clear();
                    txtSL1.Clear();
                    txtEL1.Clear();
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                   
                    //LeaveTypeCal();
                    FillLeave1();

                    break;

                case "Comp":

                    string LeaveType = Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value);
                    if (LeaveType == "Full Time")
                    {
                        if (FrmView.ListSubVar != "Full Time")
                        {
                            MessageBox.Show("Please select the Full Day");
                            GrdBWDates.CurrentRow.Cells[6].Value = "";
                            return;
                        }
                    }
                    int RowCount = GrdBWDates.RowCount;
                    if (SW.SWGridCheckReapted(GrdBWDates, Convert.ToDateTime(FrmView.listvar).ToString("dd/MM/yyyy"), 6))
                    {
                        if ((GrdBWDates.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdBWDates.RowCount;
                            GrdBWDates.Rows.Add();
                            GrdBWDates.Rows[RowCount - 1].Cells[6].Value = Convert.ToDateTime(FrmView.listvar).ToString("dd/MM/yyyy");
                          
                        }
                        else
                        {
                            RowCount = GrdBWDates.RowCount;
                            GrdBWDates.CurrentRow.Cells[6].Value = Convert.ToDateTime(FrmView.listvar).ToString("dd/MM/yyyy");
                         
                        }
                    }
                    else
                    {
                        MessageBox.Show("This Co Date already exists");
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
                lblpage.Visible = false;
                gbpage.Visible = false;
                CmbPageSize.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text == "")
                            {
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "From11");
                            }
                            else if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text != "")
                            {
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", CmbSLeaveType.Text, "", "", "", "From12");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text == "")
                            {
                                dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "From13");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text != "")
                            {
                                dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, TxtFrom.Text, TxtTo.Text, "", CmbSLeaveType.Text, "", "", "", "From14");
                            }
                            GrdLeaveRequest.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                if (MdlAuto.UserProfileActivated == 1)
                                {
                                    var Results = from row in dt.AsEnumerable()
                                                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    dt = Found;
                                }

                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdLeaveRequest.Rows.Add();
                                    GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[1].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    //GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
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
                lblpage.Visible = false;
                gbpage.Visible = false;
                CmbPageSize.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtTo.Text.Length == 10)
                        {
                            if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text == "")
                            {
                                dt = BL.SelectLeaveRequest("", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "", "", "", "", "", "To11");
                            }
                            else if (TxtSLeaveReuestNo.Text == "" && CmbSLeaveType.Text != "")
                            {
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", "", CmbSLeaveType.Text, "", "To12");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text == "")
                            {
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", TxtSLeaveReuestNo.Text, "", "", "To13");
                            }
                            else if (TxtSLeaveReuestNo.Text != "" && CmbSLeaveType.Text != "")
                            {
                                dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "To14");
                            }
                            GrdLeaveRequest.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                if (MdlAuto.UserProfileActivated == 1)
                                {
                                    var Results = from row in dt.AsEnumerable()
                                                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    dt = Found;
                                }
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdLeaveRequest.Rows.Add();
                                    GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[1].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    //GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
                                    GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                                    GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void TxtSLeaveReuestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LeaveRequestEmp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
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

        private void TxtSLeaveReuestNo_Enter(object sender, EventArgs e)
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
                SW.VisibleF1Hlp(TxtSLeaveReuestNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLeaveReuestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LeaveRequestEmp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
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

        private void TxtSLeaveReuestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LeaveRequestEmp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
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

        private void TxtSLeaveReuestNo_Leave(object sender, EventArgs e)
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

        private void TxtSLeaveReuestNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLeaveReuestNo.Text != "")
                {
                    gbpage.Visible = false;
                    CmbPageSize.Visible = false;
                    lblpage.Visible = false;
                    if (TxtTo.Text == "" && CmbSLeaveType.Text == "")
                    {
                        dt = BL.SelectLeaveRequest("", "", "", "", "", TxtSLeaveReuestNo.Text, "", "", "SLeaveReuestNo11");
                    }
                    else if (TxtTo.Text == "" && CmbSLeaveType.Text != "")
                    {
                        dt = BL.SelectLeaveRequest("", "", "", "", "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "SLeaveReuestNo12");
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text == "")
                    {
                        dt = BL.SelectLeaveRequest("",TxtFrom.Text , TxtTo.Text, "", "", TxtSLeaveReuestNo.Text, "", "", "SLeaveReuestNo13");
                    }
                    else if (TxtTo.Text != "" && CmbSLeaveType.Text != "")
                    {
                        dt = BL.SelectLeaveRequest("",TxtFrom.Text , TxtTo.Text, "", "", TxtSLeaveReuestNo.Text, CmbSLeaveType.Text, "", "SLeaveReuestNo14");
                    }
                    GrdLeaveRequest.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            var Results = from row in dt.AsEnumerable()
                                          where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }
                            dt = Found;
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLeaveRequest.Rows.Add();
                            GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[1].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                            //GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["LeaveType"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void CmbSLeaveType_Enter(object sender, EventArgs e)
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
                String StrDepartmentName = "";
                CmbSLeaveType.Items.Clear();
                dt = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "CmbsEnter");
                CmbSLeaveType.Items.Clear();
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        StrDepartmentName = dt.Rows[i]["LeaveType"].ToString();

                        if (StrDepartmentName != "" && StrDepartmentName != null)
                        {
                            CmbSLeaveType.Items.Add(StrDepartmentName);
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

        private void CmbSLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSLeaveType.Text != "")
                {
                    if (TxtTo.Text == "" && TxtSLeaveReuestNo.Text == "")
                    {
                        dt = BL.SelectLeaveRequest("", "", "", "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType1");
                    }
                    else if (TxtTo.Text == "" && TxtSLeaveReuestNo.Text != "")
                    {
                        dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, "", "", "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType2");
                    }
                    else if (TxtTo.Text != "" && TxtSLeaveReuestNo.Text == "")
                    {
                        dt = BL.SelectLeaveRequest("", TxtFrom.Text, TxtTo.Text, "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType3");
                    }
                    else if (TxtTo.Text != "" && TxtSLeaveReuestNo.Text != "")
                    {
                        dt = BL.SelectLeaveRequest(TxtSLeaveReuestNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", CmbSLeaveType.Text, "", "CmbSLeaveType3");
                    }
                    GrdLeaveRequest.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            var Results = from row in dt.AsEnumerable()
                                          where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }
                            dt = Found;
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdLeaveRequest.Rows.Add();
                            GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["SlNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[1].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                           // GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["LeaveType"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
                            GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                            GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
               // SW.SWCntrlsClear(this);
                CmbSLeaveType.SelectedIndex = -1;
                CodeGen();
                if (MdlAuto.UserProfileActivated == 1)
                {
                    FillGridEmployee1();
                }
                else
                {
                    FillGrid1();
                }
               
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                gbpage.Visible = true;
                CmbPageSize.Visible = true;
                lblpage.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveRequest_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[1].Value) != "")
                {
                    if (GrdLeaveRequest.CurrentCell.ColumnIndex == 9)
                    {
                      //  FrmLeaveRequestEmp_Activated("", e);
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User Leave Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Leave Request");
                        }
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");
                        DisplayHtTable(Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[1].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[1].Value));
                        TpLeaveRequest.SelectedTab = Add;
                        TxtEmployeeCode.Focus();
                       
                    }
                    else if (GrdLeaveRequest.CurrentCell.ColumnIndex == 10)
                    {
                        //FrmLeaveRequestEmp_Activated("", e);
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            SW.SetFunctionalrights("User Profile", "User Leave Request");
                        }
                        else
                        {
                            SW.SetFunctionalrights("HR", "Leave Request");
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_LeaveRequestApproval", "LeaveRequestNo", Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[1].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                      
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLeaveRequest(Convert.ToString(GrdLeaveRequest.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "", "Delete");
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
                            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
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

        private void GrdLeaveRequest_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveRequest_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpLeaveRequest_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpLeaveRequest.SelectedTab.Text == "Edit")
                {
                   
                  
                    GrdBWDates.Rows.Clear();
                    GrdLeave.Rows.Clear();
                    TxtLeaveFrom.Clear();
                    TxtLeaveTo.Clear();
                    TxtSl.Clear();
                    TxtCl.Clear();
                    TxtEl.Clear();
                    TxtCo.Clear();
                    SW.SWCntrlsClear(this);
                    GridTrade.Rows = 1;

                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    if (MdlAuto.UserProfileActivated == 1)
                    {
                        FillGridEmployee();
                    }
                    else
                    {
                        FillGrid();
                    }
                    gbpage.Visible = true;
                    CmbPageSize.Visible = true;
                    lblpage.Visible = true;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdBWDates.Rows.Clear();
                        GrdLeave.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        StrAction = "Save";
                        if (MdlAuto.UserProfileActivated == 1)
                        {
                            UserProfile();
                        }
                        else
                        {
                            TxtEmployeeCode.Focus();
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
        private void FillGrid1()
        {
            GrdLeaveRequest.Rows.Clear();
            DataTable dt1 = new DataTable();

            dt1 = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "Fill1");

            int row = dt1.Rows.Count;
            if (row > 0)
            {
                //GrdLeaveRequest.AutoGenerateColumns = false;
                //GrdLeaveRequest.DataSource = dt1;
                //SW.SWRowHeaderNo(GrdLeaveRequest);

                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[j].Cells[0].Value = dt1.Rows[j]["SlNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[1].Value = dt1.Rows[j]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["EmployeeCode"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[4].Value = dt1.Rows[j]["EmployeeName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[5].Value = dt1.Rows[j]["DepartmentName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[6].Value = dt1.Rows[j]["DesignationName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
        }
        private void FillGridEmployee1()
        {
            GrdLeaveRequest.Rows.Clear();
            DataTable dt1 = new DataTable();

            dt1 = BL.SelectLeaveRequest(MdlAuto.StrUserName, "", "", "", "", "", "", "", "Fill1emp");

            int row = dt1.Rows.Count;
            if (row > 0)
            {
                //GrdLeaveRequest.AutoGenerateColumns = false;
                //GrdLeaveRequest.DataSource = dt1;
                //SW.SWRowHeaderNo(GrdLeaveRequest);

                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[j].Cells[0].Value = dt1.Rows[j]["SlNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[1].Value = dt1.Rows[j]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["EmployeeCode"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[4].Value = dt1.Rows[j]["EmployeeName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[5].Value = dt1.Rows[j]["DepartmentName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[6].Value = dt1.Rows[j]["DesignationName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
        }
        private void FillGrid()
        {
            GrdLeaveRequest.Rows.Clear();
            DataTable dt1 = new DataTable();

            dt1 = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "Fill");

            int row = dt1.Rows.Count;
            if (row > 0)
            {
                //GrdLeaveRequest.AutoGenerateColumns = false;
                //GrdLeaveRequest.DataSource = dt1;
                //SW.SWRowHeaderNo(GrdLeaveRequest);

                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[j].Cells[0].Value = dt1.Rows[j]["SlNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[1].Value = dt1.Rows[j]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["EmployeeCode"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[4].Value = dt1.Rows[j]["EmployeeName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[5].Value = dt1.Rows[j]["DepartmentName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[6].Value = dt1.Rows[j]["DesignationName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }
              
            //dt = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "Fill");
            //if (MdlAuto.UserProfileActivated == 1)
            //{
            //    var Results = from row in dt.AsEnumerable()
            //                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
            //                  select row;
            //    DataTable Found = new DataTable();
            //    if (Results.Any())
            //    {
            //        Found = Results.CopyToDataTable();
            //    }
            //    dt = Found;
            //}
           // FillPageWise();
            //cmd = new SqlCommand("Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest where AccountYear='"+ MdlAuto .StrAccYear +"' order by LeaveRequestDate desc", con);
            //if (dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt.Rows.Count; i++)
            //    {
            //        GrdLeaveRequest.Rows.Add();
            //        GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
            //        GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
            //        GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
            //    }
            //}
        }
        private void FillGridEmployee()
        {
            GrdLeaveRequest.Rows.Clear();
            DataTable dt1 = new DataTable();

            dt1 = BL.SelectLeaveRequest(MdlAuto.StrUserName, "", "", "", "", "", "", "", "Fillempolyee");

            int row = dt1.Rows.Count;
            if (row > 0)
            {
                //GrdLeaveRequest.AutoGenerateColumns = false;
                //GrdLeaveRequest.DataSource = dt1;
                //SW.SWRowHeaderNo(GrdLeaveRequest);

                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[j].Cells[0].Value = dt1.Rows[j]["SlNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[1].Value = dt1.Rows[j]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[3].Value = dt1.Rows[j]["EmployeeCode"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[4].Value = dt1.Rows[j]["EmployeeName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[5].Value = dt1.Rows[j]["DepartmentName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[6].Value = dt1.Rows[j]["DesignationName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(dt1.Rows[j]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNo(GrdLeaveRequest);
            }

            //dt = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "Fill");
            //if (MdlAuto.UserProfileActivated == 1)
            //{
            //    var Results = from row in dt.AsEnumerable()
            //                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
            //                  select row;
            //    DataTable Found = new DataTable();
            //    if (Results.Any())
            //    {
            //        Found = Results.CopyToDataTable();
            //    }
            //    dt = Found;
            //}
            // FillPageWise();
            //cmd = new SqlCommand("Select Distinct LeaveRequestNo,LeaveRequestDate,LeaveType,LeaveFrom,LeaveTo From Tbl_LeaveRequest where AccountYear='"+ MdlAuto .StrAccYear +"' order by LeaveRequestDate desc", con);
            //if (dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt.Rows.Count; i++)
            //    {
            //        GrdLeaveRequest.Rows.Add();
            //        GrdLeaveRequest.Rows[i].Cells[0].Value = dt.Rows[i]["LeaveRequestNo"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
            //        GrdLeaveRequest.Rows[i].Cells[2].Value = dt.Rows[i]["LeaveType"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[3].Value = dt.Rows[i]["EmployeeCode"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[6].Value = dt.Rows[i]["DesignationName"].ToString();
            //        GrdLeaveRequest.Rows[i].Cells[7].Value = Convert.ToDateTime(dt.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
            //        GrdLeaveRequest.Rows[i].Cells[8].Value = Convert.ToDateTime(dt.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
            //    }
            //}
        }

        public void DisplayDtTable(String Leavereqn)
        {
            DataTable datat = new DataTable();
            datat = BL.SelectLeaveRequest(Leavereqn, "", "", "", "", "", "", "", "SelectDt");
            GrdBWDates.Rows.Clear();
            if (datat.Rows.Count > 0)
            {
                for (int i = 0; i < datat.Rows.Count; i++)
                {
                    GrdBWDates.Rows.Add();
                    GrdBWDates.Rows[i].Cells[0].Value = Convert.ToDateTime(datat.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                    GrdBWDates.Rows[i].Cells[4].Value = datat.Rows[i]["NoonType"].ToString();
                    GrdBWDates.Rows[i].Cells[1].Value = datat.Rows[i]["TypeOfLeave"].ToString();
                    GrdBWDates.Rows[i].Cells[2].Value = datat.Rows[i]["LeaveFormat"].ToString();
                    GrdBWDates.Rows[i].Cells[3].Value = datat.Rows[i]["leavebalance"].ToString();
                    GrdBWDates.Rows[i].Cells[5].Value = datat.Rows[i]["LeaveRequestNo"].ToString();
                    if (string.IsNullOrEmpty(datat.Rows[i]["CompoffDate"].ToString()))
                    {
                        GrdBWDates.Rows[i].Cells[6].Value = "";
                    }
                    else
                    {
                        GrdBWDates.Rows[i].Cells[6].Value = Convert.ToDateTime(datat.Rows[i]["CompoffDate"]).ToString("dd/MM/yyyy");
                    }
                }
            }
            //fillleaveInfo1();
            FillLeave1();


            //DataTable count = new DataTable();
            //count = BL.SelectLeaveRequest(Leavereqn, "", "", "", "", "", "", "", "Count");
            //if (count.Rows.Count > 0)
            //{
            //    for (int i = 0; i < count.Rows.Count; i++)
            //    {
            //        if (count.Rows[i]["TypeOfLeave"].ToString() == "CASUAL LEAVE")
            //        {
            //            int l = Convert.ToInt16(TxtCl.Text) - Convert.ToInt16(count.Rows[i]["lea"].ToString());
            //            TxtCL1.Text = l.ToString();
            //        }
            //        else if (count.Rows[i]["TypeOfLeave"].ToString() == "SICK LEAVE")
            //        {
            //            int l1 = Convert.ToInt16(TxtSl.Text) - Convert.ToInt16(count.Rows[i]["lea"].ToString());
            //            txtSL1.Text = l1.ToString();
            //        }
            //        else if (count.Rows[i]["TypeOfLeave"].ToString() == "EARNED LEAVE")
            //        {
            //            int l2 =  Convert.ToInt16(TxtEl.Text)-Convert.ToInt16(count.Rows[i]["lea"].ToString()) ;
            //           txtEL1.Text = l2.ToString();
            //        }
            //    }
            //}
        }

        public void DisplayHtTable(String LeaveRequestNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLeaveRequest(LeaveRequestNo, "", "", "", "", "", "", "", Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["LeaveRequestNo"].ToString().Split('/');
                    TxtLeaveReqNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtLeaveReqDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    //CmbLeaveType.Text = SelectDtData.Rows[i]["LeaveType"].ToString();
                    TxtBalanceLeave.Text = SelectDtData.Rows[i]["BalanceLeave"].ToString();
                    TxtLeaveFrom.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    TxtLeaveTo.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                    TxtSubject.Text = SelectDtData.Rows[i]["Subject"].ToString();
                    richTxtDescription.Text = SelectDtData.Rows[i]["Description"].ToString();
                    TXtNoofDay.Text = SelectDtData.Rows[i]["NoofDays"].ToString();
                    TxtCl.Text = SelectDtData.Rows[i]["CL"].ToString();
                    TxtSl.Text = SelectDtData.Rows[i]["SL"].ToString();
                    TxtEl.Text = SelectDtData.Rows[i]["EL"].ToString();
                    TxtCo.Text = SelectDtData.Rows[i]["CO"].ToString();
                    TxtCL1.Text = SelectDtData.Rows[i]["CL"].ToString();
                    txtSL1.Text=SelectDtData.Rows[i]["SL"].ToString();
                    txtEL1.Text = SelectDtData.Rows[i]["EL"].ToString();
                    Txtyear.Text = SelectDtData.Rows[i]["MonYear"].ToString();
                    cmbmonth.Text = SelectDtData.Rows[i]["MonthNo"].ToString();
                    if (SelectDtData.Rows[i]["LeaveType"].ToString() == "Optional Leave")
                    {
                        cmboptionalleave.Visible = true;

                        cmboptionalleave.Text = Convert.ToDateTime(SelectDtData.Rows[i]["OptionalLeaveDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        cmboptionalleave.Visible = false;
                    }
                    CmbNoonType.Text = SelectDtData.Rows[i]["NoonType"].ToString();
                    CmbNoonTypeTo.Text = SelectDtData.Rows[i]["NoonTypeTo"].ToString();
                    if (SelectDtData.Rows[i]["SpecialLeave"].ToString() == "1")
                    {
                        ChkSpecialLeave.Checked = true;
                    }
                    else
                    {
                        ChkSpecialLeave.Checked = false;
                    }
                    if (SelectDtData.Rows[i]["AdvanceLeave"].ToString() == "1")
                    {
                        ChkAdvanceLeave.Checked = true;
                    }
                    else
                    {
                        ChkAdvanceLeave.Checked = false;
                    }
                }
            }
        }

        private void TxtSubject_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSubject_Leave(object sender, EventArgs e)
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

        private void CmbLeaveType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                if (CmbLeaveType.Text == "CASUAL LEAVE")
                {
                    dt = BL.SelectLeave1(TxtEmployeeCode.Text, "", "", "CasualLeave");
                    if (dt.Rows.Count > 0)
                    {
                        TxtCl.Text = dt.Rows[0]["leavebalance"].ToString();
                    }
                }

                if (CmbLeaveType.Text == "SICK LEAVE")
                {
                    dt = BL.SelectLeave1(TxtEmployeeCode.Text, "", "", "SickLeave");
                    if (dt.Rows.Count > 0)
                    {
                        TxtSl.Text = dt.Rows[0]["leavebalance"].ToString();
                    }
                }


            //    DataTable dt1 = new DataTable();
            //    dt1 = BL.Selectleave(TxtAccountYear.Text, "AddLeaveDays", "");
            //    //string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
            //    TxtBalanceLeave.Text = "0";
            //    string format1 = "yyyy-MM-dd HH:mm:ss";
            //    string date1 = TxtLeaveReqDate.Text;
            //    DateTime a1 = Convert.ToDateTime(date1);
            //    string b1 = a1.ToString(format1);
            //    DataTable dt = new DataTable();
            //    cmboptionalleave.Visible = false;
            //    String LeaveType = "";
            //    if (CmbLeaveType.Text == "FN" || CmbLeaveType.Text == "AN")
            //    {
            //        LeaveType = "Annual Leave";
            //    }
            //    else
            //    {
            //        LeaveType = CmbLeaveType.Text;
            //    }
            //    dt = BL.SelectLeavedayscalculation(LeaveType, TxtEmployeeCode.Text, b1, TxtAccountYear.Text);
            //    //SqlDataAdapter da = new SqlDataAdapter("USPS_Leavedayscalculation '" + LeaveType + "','" + TxtEmployeeCode.Text + "','" + b1 + "','" + TxtAccountYear.Text + "'", con);
            //    if (CmbLeaveType.Text != "")
            //    {
            //        DataView dataView = new DataView(dt, "LeaveType='" + LeaveType + "'", "", DataViewRowState.CurrentRows);
            //        if (dataView.Count > 0)
            //        {
            //            if (Convert.ToDouble(dataView[0][9]) < 0)
            //            {
            //                TxtBalanceLeave.Text = "0";
            //            }
            //            else
            //            {
            //                TxtBalanceLeave.Text = dataView[0][9].ToString();
            //            }
            //        }
            //    }
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    if (TxtBalanceLeave.Text == "0")
                    {
                        MessageBox.Show("There is no Balance Optional Leave", CompanyName);
                        CmbLeaveType.SelectedIndex = -1;
                    }
                    else
                    {
                        Optionleavecalc();
                    }
                }
                else
                {
                    TxtLeaveFrom.Enabled = true;
                    TxtLeaveTo.Enabled = true;
                    DTP1.Visible = true;
                    DTP2.Visible = true;
                }
                if (CmbLeaveType.Text == "Comp Off")
                {
                    if (TxtBalanceLeave.Text == "0")
                    {
                        MessageBox.Show("There is no Comp Off", CompanyName);
                        CmbLeaveType.SelectedIndex = -1;
                    }
                }
                if (CmbLeaveType.Text != "")
                {
                    TxtSubject.Text = "Applied For " + CmbLeaveType.Text;
                }
                else
                {
                    TxtSubject.Text = "";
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

        public void Optionleavecalc()
        {
            cmboptionalleave.Items.Clear();
            string format1 = "yyyy-MM-dd HH:mm:ss";
            string date1 = TxtLeaveReqDate.Text;
            DateTime a1 = Convert.ToDateTime(date1);
            string b1 = a1.ToString(format1);

            DataTable dtdataselect = new DataTable();
            dtdataselect = BL.Selectleave("Optional", "SOptional", Convert.ToDateTime(TxtLeaveReqDate.Text).ToString("dd/MMM/yyyy"));
            for (int i = 0; i < dtdataselect.Rows.Count; i++)
            {
                cmboptionalleave.Items.Add(Convert.ToDateTime(dtdataselect.Rows[i]["leaveDate"].ToString()).ToString("dd/MM/yyyy"));
            }
            cmboptionalleave.Visible = true;
        }

        private void cmboptionalleave_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = cmboptionalleave.Text;
                TxtLeaveTo.Text = cmboptionalleave.Text;
                TxtLeaveFrom.Enabled = false;
                TxtLeaveTo.Enabled = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmboptionalleave_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtLeaveFrom.Text = cmboptionalleave.Text;
                TxtLeaveTo.Text = cmboptionalleave.Text;
                TxtLeaveFrom.Enabled = false;
                TxtLeaveTo.Enabled = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cmboptionalleave_KeyPress(object sender, KeyPressEventArgs e)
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

        private void cmboptionalleave_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtLeaveFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10)
                    {
                        dt = BL.Selectleave(TxtAccountYear.Text, "AddLeaveDays", "");
                        //string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                        String Temp = "";
                        Temp = SW.SWGet_Name("LeaveType", "Tbl_HoildayDatesLeave", "HolidayDate", Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy"));
                        if (Temp != "")
                        {
                            //MessageBox.Show("You are selected " + Temp + " date", CompanyName);
                            //TxtLeaveFrom.Text = "";
                            //return;
                        }
                        if (StrAction == "Save")
                        {
                            DataTable DtData = new DataTable();

                            //DtData = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", TxtLeaveFrom.Text, "LeaveFrom1");
                            //if (DtData.Rows.Count > 0)
                            //{
                            //    int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());
                            //    if (_Counts > 2)
                            //    {
                            //        //MessageBox.Show("Leave Request for " + TxtLeaveFrom.Text + " should be applied with in two working days", CompanyName);
                            //        //TxtLeaveFrom.Clear();
                            //        //TxtLeaveFrom.Focus();
                            //        //return;
                            //    }
                            //}
                        }
                        else
                        {
                            //if (TxtLeaveReqNo.Text != "")
                            //{
                            //    String LeaveFrom = Convert.ToDateTime(SW.SWGet_Name("LeaveFrom", "Tbl_LeaveRequest", "LeaveRequestNo", TxtLeaveReqNo.Text + '/' + TxtAccountYear.Text)).ToString("dd/MM/yyyy");
                            //    if (LeaveFrom != TxtLeaveFrom.Text)
                            //    {
                            //        dt = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", TxtLeaveFrom.Text, "LeaveFrom1");
                            //        int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());
                            //        if (_Counts > 2)
                            //        {
                            //            //MessageBox.Show("Leave Request for " + TxtLeaveFrom.Text + " should be applied with in two working days", CompanyName);
                            //            //TxtLeaveFrom.Clear();
                            //            //TxtLeaveFrom.Focus();
                            //            //return;
                            //        }
                            //    }
                            //}
                        }
                    }
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text,TxtEmployeeCode.Text, "NoofDays");
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void TxtLeaveTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveTo.Text.Length == 10)
                    {
                        dt = BL.Selectleave(TxtAccountYear.Text, "AddLeaveDays", "");
                        String Temp = "";
                        Temp = SW.SWGet_Name("LeaveType", "Tbl_HoildayDatesLeave", "HolidayDate", Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MMM/yyyy"));
                        if (Temp != "")
                        {
                            //MessageBox.Show("You are selected " + Temp + " date", CompanyName);
                            //TxtLeaveTo.Text = "";
                            //return;
                        }
                    }
                    DataTable DtDataBetween = new DataTable();
                    DataTable DtDataBetween1 = new DataTable();
                    DateTime date=new DateTime();
                    DateTime date2=new DateTime();
                    ////check the inBetweenDate  leave ////
                    DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text),TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MM/yyyy"), "GetLeave");
                    DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MM/yyyy"), "GetLeave");
                    if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)
                    {
                        date = Convert.ToDateTime(TxtLeaveFrom.Text);
                        date2 = Convert.ToDateTime(TxtLeaveTo.Text);
                        if (date2 > date)
                        {
                            List<DateTime> GetallDates = new List<DateTime>();

                            int starting = date.Day;
                            int ending = date2.Day;
                            for (DateTime i = date; i <= date2; i = i.AddDays(1))
                            {
                                GetallDates.Add(i);
                            }
                            GrdBWDates.Rows.Clear();
                            int Count = 0;
                            if (GetallDates.Count > 0)
                            {
                                for (int k = 0; k < GetallDates.Count; k++)
                                {
                                    GrdBWDates.Rows.Add();
                                    GrdBWDates.Rows[Count].Cells[0].Value = GetallDates[k].ToString("dd/MM/yyyy");
                                    Count = Count + 1;
                                }
                            }
                            ///calcute the No of Days///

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

                        }
                    }
                    else
                    {
                        ///inBetween Dates No Leaves///
                        ///calcute the No of Days///
                        if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                        {
                            DataTable DtData = new DataTable();
                            DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                            if (DtData.Rows.Count > 0)
                            {
                                TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                            }
                            else
                            {
                                TXtNoofDay.Text = "0";
                            }
                        }
                        //end---

                        if (TxtLeaveTo.Text.Length == 10)
                        {
                            if (TxtLeaveFrom.Text != "" && TxtLeaveFrom.Text != TxtLeaveTo.Text)
                            {
                                DateTime date3, date4;
                                date3 = Convert.ToDateTime(TxtLeaveFrom.Text);
                                date4 = Convert.ToDateTime(TxtLeaveTo.Text);
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    GetAllDatesAndInitializeTickets(date3, date4);
                                }
                            }
                        }

                    }




                    if (TxtLeaveTo.Text.Length == 10)
                    {
                        if ((TxtLeaveFrom.Text != "") && (TxtLeaveTo.Text != ""))
                        {
                            DateTime datef = Convert.ToDateTime(TxtLeaveFrom.Text);
                            DateTime datet = Convert.ToDateTime(TxtLeaveTo.Text);
                            if (datef == datet)
                            {
                                DataTable Dt = new DataTable();
                                Dt = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, datef.ToString("dd/MM/yyyy"), "GetLeave");
                                if (Dt.Rows.Count > 0)
                                {
                                    GrdBWDates.Rows.Clear();
                                    TXtNoofDay.Text = "0.00";
                                }
                                else
                                {
                                    GrdBWDates.Rows.Clear();
                                    GrdBWDates.Rows[0].Cells[0].Value = datef.ToString("dd/MM/yyyy");
                                    TXtNoofDay.Text = "1";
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
        public void GetAllDatesAndInitializeTickets(DateTime date, DateTime date2)
        {
         //   DateTime date3;

            DataTable dt = new DataTable();
          //  dt = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text, "GetLeave");
           
            date = Convert.ToDateTime(TxtLeaveFrom.Text);
            date2 = Convert.ToDateTime(TxtLeaveTo.Text);
            if (date2 > date)
            {
                List<DateTime> allDates = new List<DateTime>();

                int starting = date.Day;
                int ending = date2.Day;
                for (DateTime i = date; i <= date2; i = i.AddDays(1))
                {
                    allDates.Add(i);
                }
                //for (int i = starting; i <= ending; i++)
                //{
                //    allDates.Add(new DateTime(date.Year, date.Month, i));
                //}
                GrdBWDates.Rows.Clear();
                int Count = 0;
                if (allDates.Count > 0)
                {
                    for (int k = 0; k < allDates.Count; k++)
                    {
                       
                        dt = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text),TxtEmployeeCode.Text, CmbNoonTypeTo.Text, allDates[k].ToString("dd/MM/yyyy"), "GetLeave");
                        if (dt.Rows.Count > 0)
                        {

                        }
                        else
                        {
                               
                                GrdBWDates.Rows.Add();
                                GrdBWDates.Rows[Count].Cells[0].Value = allDates[k].ToString("dd/MM/yyyy");
                                Count = Count + 1;
                        }
                    }
                }
            }
          
        }

        private void CmbNoonType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        
                        DataTable DtDataBetween = new DataTable();
                        DataTable DtDataBetween1 = new DataTable();
                        DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)  //Inbetween Dates Is true///
                        {
                            ///calcute the No of Days///
                            DateTime date = new DateTime();
                            DateTime date2 = new DateTime();
                            date = Convert.ToDateTime(TxtLeaveFrom.Text);
                            date2 = Convert.ToDateTime(TxtLeaveTo.Text);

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
                        }
                        else
                        {
                            DataTable DtData = new DataTable();
                            DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                            if (DtData.Rows.Count > 0)
                            {
                                TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                            }
                            else
                            {
                                TXtNoofDay.Text = "0";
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

        private void CmbNoonTypeTo_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        
                        DataTable DtDataBetween = new DataTable();
                        DataTable DtDataBetween1 = new DataTable();
                        DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(TxtLeaveTo.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)  //Inbetween Dates Is true///
                        {
                            ///calcute the No of Days///
                            DateTime date = new DateTime();
                            DateTime date2 = new DateTime();
                            date = Convert.ToDateTime(TxtLeaveFrom.Text);
                            date2 = Convert.ToDateTime(TxtLeaveTo.Text);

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
                        }
                        else
                        {
                            DataTable DtData = new DataTable();
                            DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                            if (DtData.Rows.Count > 0)
                            {
                                TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                            }
                            else
                            {
                                TXtNoofDay.Text = "0";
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

        private void CmbNoonType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbNoonType_KeyDown(object sender, KeyEventArgs e)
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

        private void ChkSpecialLeave_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSpecialLeave.Checked == true)
                {
                    ChkAdvanceLeave.Checked = false;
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

        private void ChkAdvanceLeave_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAdvanceLeave.Checked == true)
                {
                    ChkSpecialLeave.Checked = false;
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

        private void CmbLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //dt = BL.Selectleave("", "leaveList", "");
                //if (dt.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        if (dt.Rows[i]["LeaveType"].ToString() != CmbSLeaveType.Items.ToString())
                //        {
                //            CmbLeaveType.Items.Add(dt.Rows[i]["LeaveType"].ToString());
                //        }
                //    }
                //}

                if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                {
                    if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                    {
                        DataTable DtData = new DataTable();
                        DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text,TxtEmployeeCode.Text, "NoofDays");
                        if (DtData.Rows.Count > 0)
                        {
                            TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        }
                        else
                        {
                            TXtNoofDay.Text = "0";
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

        private void FrmLeaveRequestEmp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Request", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Request", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.UserProfileActivated == 0)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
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
                if (MdlAuto.UserProfileActivated == 0)
                {
                    SW.VisibleF1Hlp(LblS6, LblHelp1, 0);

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

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (MdlAuto.UserProfileActivated == 0)
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (MdlAuto.UserProfileActivated == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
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

        private void CmbLeaveType_Enter(object sender, EventArgs e)
        {
            try
            {
                dt = BL.Selectleave("", "leaveList", "");
                if (dt.Rows.Count > 0)
                {
                    CmbLeaveType.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmbLeaveType.Items.Add(dt.Rows[i]["LeaveType"].ToString());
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

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtEmployeeCode.Text != "")
            {
                fillleaveInfo1();
                FillLeave1();
               
            }
        }


        private void GrdBWDates_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if ((TxtLeaveFrom.Text != "") && (TxtLeaveTo.Text) == "")
            {
                //GrdBWDates.Rows[0].Cells[0].Value = Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MM/yyyy");
            }

            if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
            {
                if (Convert.ToDateTime(TxtLeaveFrom.Text) == Convert.ToDateTime(TxtLeaveTo.Text))
                {
                    
                    DateTime dat = Convert.ToDateTime(TxtLeaveFrom.Text);
                   // GrdBWDates.Rows[0].Cells[0].Value = dat.ToString("dd/MM/yyyy");
                }
            }

            //if (Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value) != "")
            //{

            //    if (Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value) == "CL" && TxtCL1.Text != "" && Convert.ToDouble(TxtCL1.Text) > 0)
            //    {
            //        if (Convert.ToString(GrdBWDates.CurrentRow.Cells[3].Value) == "")
            //        {
            //            Double i = Convert.ToDouble(TxtCL1.Text) - 1;
            //            TxtCL1.Text = i.ToString();
            //            GrdBWDates.CurrentRow.Cells[3].Value = i.ToString();
            //        }
            //    }
            //    else if (Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value) == "SL" && txtSL1.Text != "" && Convert.ToDouble(txtSL1.Text) > 0)
            //    {
            //        if (String.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[3].Value)))
            //        {
            //            Double j = Convert.ToDouble(txtSL1.Text) - 1;
            //            txtSL1.Text = j.ToString();
            //            GrdBWDates.CurrentRow.Cells[3].Value = j.ToString();
            //        }
            //    }
            //    else if (Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value) == "EL" && txtEL1.Text != "" && Convert.ToDouble(txtEL1.Text) > 0)
            //    {
            //        //if (Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value) != "")
            //        //{
            //        if (String.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[3].Value)))
            //        {
            //            Double k = Convert.ToDouble(txtEL1.Text) - 1;
            //            txtEL1.Text = k.ToString();
            //            GrdBWDates.CurrentRow.Cells[3].Value = k.ToString();
            //        }
            //    }
            //    else
            //    {
            //        if (Convert.ToInt32(TxtCL1.Text) == 0)
            //        {
            //            MessageBox.Show("There is No Causal leave For you ");
            //        }
            //        else if (Convert.ToInt32(txtSL1.Text) == 0)
            //        {
            //            MessageBox.Show("There is No Sick leave For you ");
            //        }
            //        else if (Convert.ToInt32(txtEL1.Text) == 0)
            //        {
            //            MessageBox.Show("There is No Earned leave For you ");
            //        }
            //    }

                
            //}


            if (CmbNoonTypeTo.Text != "" || CmbNoonType.Text != "")
            {
                for (int i = 0; i < GrdBWDates.Rows.Count; i++)
                {
                    if (Convert.ToString(GrdBWDates.Rows[i].Cells[0].Value) ==Convert.ToString(TxtLeaveFrom.Text))
                    {
                        GrdBWDates.Rows[i].Cells[4].Value = CmbNoonType.Text;
                    }

                    if (Convert.ToString(GrdBWDates.Rows[i].Cells[0].Value) == Convert.ToString(TxtLeaveTo.Text))
                    {
                        GrdBWDates.Rows[i].Cells[4].Value = CmbNoonTypeTo.Text;
                    }
                }
            }

            double TotalCl, TotalEL, TotalSL,TotalCo;
            if (TxtCL1.Text != "")
            {
                 TotalCl = Convert.ToDouble(TxtCL1.Text);
            }
            else
            {
                TotalCl = 0.00;
            }
            if (txtSL1.Text != "")
            {
                TotalSL = Convert.ToDouble(txtSL1.Text);
            }
            else
            {
                TotalSL = 0.00;
            }
            if (txtEL1.Text != "")
            {
                TotalEL = Convert.ToDouble(txtEL1.Text);
            }
            else
            {
                TotalEL = 0.00;
            }

            if (TxtCo1.Text != "")
            {
                TotalCo = Convert.ToDouble(TxtCo1.Text);
            }
            else
            {
                TotalCo = 0.00;
            }



            for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) != "")
                {
                    if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "CL")
                    {
                        if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) != "")
                        {
                            if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) == "Full Time")
                            {
                                if (TotalCl > 0)
                                {
                                    if (TotalCl >= 1)
                                    {
                                        TotalCl = TotalCl - 1;
                                        GrdBWDates.Rows[i].Cells[3].Value = TotalCl;
                                    }
                                    else
                                    {
                                        MessageBox.Show("Balance Causal Leave is Half day");
                                        return;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("There is No Causal leave For you");
                                    return;
                                }

                            }
                            else
                            {
                                if (TotalCl > 0)
                                {
                                    TotalCl = TotalCl - 0.50;
                                    GrdBWDates.Rows[i].Cells[3].Value = TotalCl;
                                }
                                else
                                {
                                    MessageBox.Show("There is No Causal leave For you");
                                    return;
                                }
                            }
                        }

                    }
                    else if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "SL")
                    {
                        if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) != "")
                        {
                            if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) == "Full Time")
                            {
                                if (TotalSL > 0)
                                {
                                    if (TotalSL >= 1)
                                    {
                                        TotalSL = TotalSL - 1;
                                        GrdBWDates.Rows[i].Cells[3].Value = TotalSL;
                                    }
                                    else
                                    {
                                        MessageBox.Show("Balance Sick Leave is Half day");
                                        return;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("There is No Sick leave For you");
                                    return;
                                }

                            }
                            else
                            {
                                if (TotalSL > 0)
                                {
                                    TotalSL = TotalSL - 0.50;
                                    GrdBWDates.Rows[i].Cells[3].Value = TotalSL;
                                }
                                else
                                {
                                    MessageBox.Show("There is No Sick leave For you");
                                    return;
                                }
                            }
                        }
                    }
                    else if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "EL")
                    {
                        if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) != "")
                        {
                            if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) == "Full Time")
                            {
                                if (TotalEL > 0)
                                {
                                    if (TotalEL >= 1)
                                    {
                                        TotalEL = TotalEL - 1;
                                        GrdBWDates.Rows[i].Cells[3].Value = TotalEL;
                                    }
                                    else
                                    {
                                        MessageBox.Show("Balance Earned Leave is Half day");
                                        return;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("There is No Earned leave For you");
                                    return;
                                }

                            }
                            else
                            {
                                if (TotalEL > 0)
                                {
                                    TotalEL = TotalEL - 0.50;
                                    GrdBWDates.Rows[i].Cells[3].Value = TotalEL;
                                }
                                else
                                {
                                    MessageBox.Show("There is No Earned leave For you");
                                    return;
                                }
                            }
                        }
                    }
                    else if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "CO")
                    {
                        if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) != "")
                        {
                            if (Convert.ToString(GrdBWDates.Rows[i].Cells[2].Value) == "Full Time")
                            {
                                if (TotalCo > 0)
                                {
                                    if (TotalCo >= 1)
                                    {
                                        TotalCo = TotalCo - 1;
                                        GrdBWDates.Rows[i].Cells[3].Value = TotalCo;
                                    }
                                    else
                                    {
                                        MessageBox.Show("Balance CO is Half day");
                                        return;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("There is No CO For you");
                                    return;
                                }

                            }
                            else
                            {
                                if (TotalCo > 0)
                                {
                                    TotalCo = TotalCo - 0.50;
                                    GrdBWDates.Rows[i].Cells[3].Value = TotalCo;
                                }
                                else
                                {
                                    MessageBox.Show("There is No CO  For you");
                                    return;
                                }
                            }
                        }
                    }

                }
           }


        }

        private void GrdBWDates_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBWDates);
        }

        private void GrdBWDates_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBWDates);
        }

        private void GrdBWDates_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdBWDates.CurrentCell.ColumnIndex == 0)
            {
                //DateTime StartDate = Convert.ToDateTime(TxtLeaveFrom.Text);
                //DateTime EndDate = Convert.ToDateTime(TxtLeaveTo.Text);
                //Double TotalDays = (EndDate - StartDate).TotalDays + 1;
                //DateTime GridDate = Convert.ToDateTime(GrdBWDates.CurrentRow.Cells[1].Value);
                //Double TotalGridStart = (GridDate - StartDate).TotalDays + 1;
                //Double TotalGridEnd = (GridDate - EndDate).TotalDays + 1;


                DateTime date1 = Convert.ToDateTime(TxtLeaveFrom.Text);
                DateTime date2 = Convert.ToDateTime(TxtLeaveTo.Text);
                if (Convert.ToString(GrdBWDates.CurrentRow.Cells[0].Value) != "")
                {
                    DateTime GridDate = Convert.ToDateTime(GrdBWDates.CurrentRow.Cells[0].Value);
                    if (date2 == date1)
                    {
                        if (GridDate == date1)
                        {
                        }
                        else
                        {
                            MessageBox.Show("The Datetime is miss matched");
                            GrdBWDates.CurrentRow.Cells[0].Value = "";
                            return;
                        }
                    }
                }
            }
                       //else if (date2 > date1)
                       //{
                       //}
            if (GrdBWDates.CurrentCell.ColumnIndex == 1)
            {
                int OverallCount = 0;
                int CountAlready = 0; 

                for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
                {


                    if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "CL")
                    {
                        Count = Count + 1;
                    }

                    DataTable dt1 = new DataTable();

                    dt1 = BL.SelectLeaveRequest(Convert.ToString(GrdBWDates.Rows[i].Cells[0].Value), "", "", "", "", "", TxtEmployeeCode.Text, "", "Gridvalidation");
                    if (dt1.Rows.Count > 0)
                    {
                       
                        //SelectDtData.Rows[i]["CL"].ToString();
                        CountAlready = Convert.ToInt32(dt1.Rows[0]["TypeOfLeave"].ToString());
                    }
                    OverallCount = Count + CountAlready;
                    if (OverallCount > 2)
                    {
                       
                        MessageBox.Show("2 CL Availed Plz Select Any Other Leave Type" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        GrdBWDates.CurrentRow.Cells[1].Value = "";
                        return;
                    }
                }
                //  GrdLeaveRequest.Rows.Clear();


            }


            
            //if (GrdBWDates.CurrentCell.ColumnIndex == 2)
            //{
                
            //}
        }


        private void CalTotalLeaveDay()
        {
            if (Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value) != "")
            {
                Double Count, Count1, _Amount, _Amount1, TotalDays, _Rate1;
                _Amount = 0; _Rate1 = 0; _Amount1 = 0; Count = 0; Count1 = 0; TotalDays = 0;
                for (int j = 0; j < GrdBWDates.RowCount - 1; j++)
                {
                    if (Convert.ToString(GrdBWDates.Rows[j].Cells[2].Value) == "Full Time")
                    {
                        Count = 1;

                    }
                    else if (Convert.ToString(GrdBWDates.Rows[j].Cells[2].Value) == "Half Time")
                    {
                        Count1 = 0.5;

                    }
                    _Amount = _Amount + Convert.ToDouble(Count);
                    _Amount1 = _Amount1 + Convert.ToDouble(Count1);


                }
                TotalDays = _Amount + _Amount1;
                Double Daycount = Convert.ToDouble(TXtNoofDay.Text);
                if (TotalDays != Daycount)
                {
                    MessageBox.Show("The Leave is miss matched");
                    GrdBWDates.CurrentRow.Cells[2].Value = "";
                    return;
                }


            }

        }
        //private void fillleaveInfo1()
        //{
        //    DataTable dataleaveType = new DataTable();
        //    DataTable dataTotalleave = new DataTable();
        //    DataTable dataleaveopen = new DataTable();
        //    DataTable dataleaveCurrent = new DataTable();
        //    GridTrade.Rows = 1;
        //    GridTrade.Cols = 5;
           
          
        //    GridTrade[0, 0] = "Leave Type";
        //    GridTrade[0, 1] = "Opening ";
        //    GridTrade[0, 2] = "Leave Avail";
        //    GridTrade[0, 3] = "Leave Taken";
        //    GridTrade[0, 4] = "Balance";

        //    GridTrade.set_ColWidth(0, 70);
        //    GridTrade.set_ColWidth(1, 60);
        //    GridTrade.set_ColWidth(2, 80);
        //    GridTrade.set_ColWidth(3, 80);
        //    GridTrade.set_ColWidth(4, 75);


        //    dataleaveType = BL.SelectLeaveRequest("", "", "",TxtEmployeeCode.Text, "", "", "", "", "GetLeaveType");

        //    GrdLeave.Rows.Clear();
        //    if (dataleaveType.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < dataleaveType.Rows.Count; i++)
        //        {
        //            GridTrade.Rows = GridTrade.Rows + 1;
        //            GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
        //            GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
        //            GridTrade[GridTrade.Rows - 1, 0]= Convert.ToString(dataleaveType.Rows[i]["leaveType"]);
        //            string MaxLeave = Convert.ToString(dataleaveType.Rows[i]["MaximumLeaves"]);
        //            string leaveCarry = Convert.ToString(dataleaveType.Rows[i]["LeaveCarryForward"]);
        //            if (leaveCarry == "Yes")
        //            {
        //                dataTotalleave = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", "", "GetLeaveOpening");
        //                if (dataTotalleave.Rows.Count > 0)
        //                {

        //                    GridTrade[GridTrade.Rows - 1, 1] = Convert.ToDouble(dataTotalleave.Rows[0]["Leaveopen"]);
        //                }
        //                else
        //                {
        //                    GridTrade[GridTrade.Rows - 1, 1] = MaxLeave;
        //                }

        //                GridTrade[GridTrade.Rows - 1, 2] = MaxLeave;


        //            }
        //            else
        //            {
        //                GridTrade[GridTrade.Rows - 1, 1] = "0";
        //                GridTrade[GridTrade.Rows - 1, 2] = MaxLeave;
        //            }


        //            dataleaveCurrent = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, Convert.ToString(dataleaveType.Rows[i]["leaveType"]), "", "", "", "GetLeaveTaken");
        //            if (dataleaveCurrent.Rows.Count > 0)
        //            {
        //                GridTrade[GridTrade.Rows - 1, 3] = dataleaveCurrent.Rows[0]["LeaveCount"];
        //            }
                    
        //            GridTrade[GridTrade.Rows - 1, 4] = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 2]) - Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 3]);

        //        }

        //    }
        //    //SW.SWRowHeaderNo(GrdLeave);
        //}
        public static void check(DateTime date1,
                             DateTime date2)
        {

         

        }
    
        private void fillleaveInfo1()
        {
            DataTable dataleaveType = new DataTable();
            DataTable dataTotalleave = new DataTable();
            DataTable dataleaveopen = new DataTable();
            DataTable dataleaveCurrent = new DataTable();
            GridTrade.Rows = 1;
            GridTrade.Cols = 5;


            GridTrade[0, 0] = "Leave Type";
            GridTrade[0, 1] = "Opening ";
            GridTrade[0, 2] = "Leave Avail";
            GridTrade[0, 3] = "Leave Taken";
            GridTrade[0, 4] = "Balance";

            GridTrade.set_ColWidth(0, 70);
            GridTrade.set_ColWidth(1, 60);
            GridTrade.set_ColWidth(2, 80);
            GridTrade.set_ColWidth(3, 80);
            GridTrade.set_ColWidth(4, 80);


            dataleaveType = BL.SelectLeaveRequest(MdlAuto.StrAccYearNew, "", "", TxtEmployeeCode.Text, "", "", "", "", "GetLeaveType");

            GrdLeave.Rows.Clear();
            if (dataleaveType.Rows.Count > 0)
            {
                for (int i = 0; i < dataleaveType.Rows.Count; i++)
                {
                    GridTrade.Rows = GridTrade.Rows + 1;
                    GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                    GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);

                    GridTrade[GridTrade.Rows - 1, 0] = Convert.ToString(dataleaveType.Rows[i]["leaveType"]);
                    GridTrade[GridTrade.Rows - 1, 1] = Convert.ToString(dataleaveType.Rows[i]["LeaveOpening"]);
                    GridTrade[GridTrade.Rows - 1, 4] = Convert.ToString(dataleaveType.Rows[i]["BalanceLeave"]);
                    GridTrade[GridTrade.Rows - 1, 3] = Convert.ToString(dataleaveType.Rows[i]["LeaveDeduction"]);

                    GridTrade[GridTrade.Rows - 1, 2] = Convert.ToString(dataleaveType.Rows[i]["CurrentMonth"]);
                    //GridTrade[GridTrade.Rows - 1, 0]= Convert.ToString(dataleaveType.Rows[i]["leaveType"]);
                    //string MaxLeave = Convert.ToString(dataleaveType.Rows[i]["MaximumLeaves"]);
                    //string leaveCarry = Convert.ToString(dataleaveType.Rows[i]["LeaveCarryForward"]);
                    //if (leaveCarry == "Yes")
                    //{
                    //    dataTotalleave = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", "", "GetLeaveOpening");
                    //    if (dataTotalleave.Rows.Count > 0)
                    //    {

                    //        GridTrade[GridTrade.Rows - 1, 1] = Convert.ToDouble(dataTotalleave.Rows[0]["Leaveopen"]);
                    //    }
                    //    else
                    //    {
                    //        GridTrade[GridTrade.Rows - 1, 1] = MaxLeave;
                    //    }

                    //    GridTrade[GridTrade.Rows - 1, 2] = MaxLeave;


                    //}
                    //else
                    //{
                    //    GridTrade[GridTrade.Rows - 1, 1] = "0";
                    //    GridTrade[GridTrade.Rows - 1, 2] = MaxLeave;
                    //}


                    //dataleaveCurrent = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, Convert.ToString(dataleaveType.Rows[i]["leaveType"]), "", "", "", "GetLeaveTaken");
                    //if (dataleaveCurrent.Rows.Count > 0)
                    //{
                    //    GridTrade[GridTrade.Rows - 1, 3] = dataleaveCurrent.Rows[0]["LeaveCount"];
                    //}

                    //GridTrade[GridTrade.Rows - 1, 4] = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 2]) - Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 3]);

                }

            }
            //SW.SWRowHeaderNo(GrdLeave);
        }
        private void FillLeave1()
        {
            double CL, SL, EL, CO = 0;
            for (int i = 0; i < GridTrade.Rows-1; i++)
            {
                if (Convert.ToString(GridTrade[i+1, 0]) == "CL")
                {
                    CL = Convert.ToDouble(GridTrade[i + 1, 3]);
                    if (StrAction == "Update")
                    {
                        CL = CL + 1;
                    }
                    TxtCL1.Text = CL.ToString();
                }
                if (Convert.ToString(GridTrade[i + 1, 0]) == "SL")
                {
                    // txtSL1.Text = Convert.ToString(GridTrade[i + 1, 4]);
                    SL = Convert.ToDouble(GridTrade[i + 1, 3]);
                    if (StrAction == "Update")
                    {
                        SL = SL + 1;
                    }
                    txtSL1.Text = SL.ToString();
                }
                if (Convert.ToString(GridTrade[i + 1, 0]) == "EL")
                {
                    EL = Convert.ToDouble(GridTrade[i + 1, 3]);
                    if (StrAction == "Update")
                    {
                        EL = EL + 1;
                    }
                    txtEL1.Text = EL.ToString();
                }
                if (Convert.ToString(GridTrade[i + 1, 0]) == "CO")
                {
                    CO = Convert.ToDouble(GridTrade[i + 1, 3]);
                    if (StrAction == "Update")
                    {
                        CO = CO + 1;
                    }
                    TxtCo1.Text = CO.ToString();
                   
                }


            }
                   
        }

        private void TxtLeaveFrom_Validated(object sender, EventArgs e)
        {
            if (TxtLeaveTo.Text != "")
            {
                TxtLeaveTo.Clear();
                GrdBWDates.Rows.Clear();
                CmbNoonType.SelectedIndex = 0;
                TXtNoofDay.Clear();

            }
        }

        private void GrdBWDates_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {

                {
                    if (GrdBWDates.CurrentCell.ColumnIndex == 6)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value)))
                        {
                            if (GrdBWDates.CurrentRow.Cells[1].Value.ToString() == "CO")
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value)))
                                {
                                    Callsearch("Comp");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Leave ",SW.strCompanyName);
                                    return;
                                }
                            }
                        }
                        else
                        {
                            GrdBWDates.CurrentRow.Cells[6].ReadOnly = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBWDates_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdBWDates.CurrentCell.ColumnIndex == 1)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value)))
                {
                    string LeaveType = GrdBWDates.CurrentRow.Cells[1].Value.ToString();
                    if (LeaveType == "CO")
                    {
                        string OT = SW.SWGet_Name("OT", "Tbl_Employeemaster", "EmployeeCode", TxtEmployeeCode.Text);
                        if (!string.IsNullOrEmpty(OT))
                        {
                            int OTEligiple = Convert.ToInt32(OT);
                            if (OTEligiple == 1)
                            {
                                MessageBox.Show("This Employee have OT eligiple,So CO not Applicable", SW.strCompanyName);
                                GrdBWDates.CurrentRow.Cells[1].Value = "";
                            }
                        }
                    }
                }
            }
        }

        private void GrdBWDates_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (GrdBWDates.CurrentCell.ColumnIndex == 1 || GrdBWDates.CurrentCell.ColumnIndex == 2)
                GrdBWDates.CommitEdit(DataGridViewDataErrorContexts.Commit);
        }

        private void GrdBWDates_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdBWDates.CurrentCell.ColumnIndex == 6)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value)))
                        {
                            if (GrdBWDates.CurrentRow.Cells[1].Value.ToString() == "CO")
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value)))
                                {
                                    Callsearch("Comp");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Leave ", SW.strCompanyName);
                                    return;
                                }
                            }
                        }
                        else
                        {
                            GrdBWDates.CurrentRow.Cells[6].ReadOnly = true;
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

        private bool CheckCovalidate()
        {
            bool Check;
            Check = false;
            for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
            {
                string LeaveType = GrdBWDates.Rows[i].Cells[1].Value.ToString();
                if (LeaveType == "CO")
                {
                    if (GrdBWDates.Rows[i].Cells[6].Value != null)
                    {
                        if (GrdBWDates.Rows[i].Cells[6].Value.ToString() != "")
                        {
                            Check = false;

                        }
                        else
                        {
                            Check = true;
                            return Check;
                        }

                    }
                    else
                    {
                        Check = true;
                        return Check;
                    }
                }
            }

            return Check;
        }

        private void GrdBWDates_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBWDates, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                //if ((int)e.KeyCode == keyCode)
                //{
                    if (GrdBWDates.CurrentCell.ColumnIndex == 6)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[1].Value)))
                        {
                            if (GrdBWDates.CurrentRow.Cells[1].Value.ToString() == "CO")
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.CurrentRow.Cells[2].Value)))
                                {
                                    Callsearch("Comp");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestEmp");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Leave ", SW.strCompanyName);
                                    return;
                                }
                            }
                        }
                        else
                        {
                            GrdBWDates.CurrentRow.Cells[6].ReadOnly = true;
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdBWDates.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.STRowDeleteNew(GrdBWDates);

                        }

                    }

                }

                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBWDates.Rows.Insert(GrdBWDates.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdBWDates);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool CheckRepeated()
        {
            bool check;
            check = true;

            DataTable DtCheck = new DataTable();
            DtCheck = BL.SelectLeaveRequest("", "", "", TxtEmployeeCode.Text, "", "", "", "", "CheckRepeated");
            DateTime? LeaveDate = null;
            for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
            {

                if (!string.IsNullOrEmpty(Convert.ToString(GrdBWDates.Rows[i].Cells[0].Value)))
                {
                    LeaveDate = Convert.ToDateTime(GrdBWDates.Rows[i].Cells[0].Value.ToString());
                }
                else
                {
                    LeaveDate = null;
                }

                if (LeaveDate != null)
                {
                    if (DtCheck.Rows.Count > 0)
                    {
                        var Results = from row in DtCheck.AsEnumerable()
                                      where ((row.Field<DateTime>("Date") == LeaveDate))
                                      select row;
                        DataTable Found = new DataTable();
                        if (Results.Any())
                        {
                            Found = Results.CopyToDataTable();
                        }
                        if (Found.Rows.Count > 0)
                        {
                            MessageBox.Show("This Date " + Convert.ToDateTime(LeaveDate).ToString("dd/MM/yyyy") + " is Already Requested for this employee", SW.strCompanyName);
                            check = false;
                            return check;
                        }
                    }
                }
            }
            return check;
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillPageWise();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillPageWise();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillPageWise();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillPageWise();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    if (this.TotalPage > 0)
                    {
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                    }
                }

            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            sw.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillPageWise();
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillPageWise();
            TxtPageNo_Validated("", e);
        }

        public DataTable GetData()
        {
            DataTable dt1 = new DataTable();

            try
            {
                dt1 = BL.SelectLeaveRequest("", "", "", "", "", "", "", "", "Fill");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            }
            return dt1;
        }

        private void CalculateTotalPages(int PageSize)
        {

            int rowCount = MainDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }
        public void FillPageWise()
        {
            int m = 1;
            bool b = false;
            int s = MainDt.Rows.Count;
            //setRowNumber(GrdSRecon);
            if (TxtPageNo.Text == "")
            {
                TxtPageNo.Text = "1";
            }
            GrdLeaveRequest.Rows.Clear();
            // GrdJobcardEdit.Rows.Count = 1;
            if (CmbPageSize.Text == "25")
            {
                m = 25;
                if (m > s)
                {
                    b = true;
                }

            }
            if (CmbPageSize.Text == "50")
            {
                m = 50;
                if (m > s)
                {
                    b = true;
                }
            }
            if (CmbPageSize.Text == "75")
            {
                m = 75;
                if (m > s)
                {
                    b = true;
                }
            }
            if (CmbPageSize.Text == "100")
            {
                m = 100;
                if (m > s)
                {
                    b = true;
                }
            }


            if (b == true)
            {
                m = s;
            }
            int n = m * (Convert.ToInt32(TxtPageNo.Text));
            if (n > MainDt.Rows.Count)
            {
                n = MainDt.Rows.Count;
            }

            if (Convert.ToInt32(TxtPageNo.Text) == 1)
            {
           
                for (int j = 0; j < (m); j++)
                {
                        GrdLeaveRequest.Rows.Add();
                        GrdLeaveRequest.Rows[j].Cells[0].Value = MainDt.Rows[j]["SlNo"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[1].Value = MainDt.Rows[j]["LeaveRequestNo"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(MainDt.Rows[j]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                       // GrdLeaveRequest.Rows[j].Cells[3].Value = MainDt.Rows[j]["LeaveType"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[3].Value = MainDt.Rows[j]["EmployeeCode"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[4].Value = MainDt.Rows[j]["EmployeeName"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[5].Value = MainDt.Rows[j]["DepartmentName"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[6].Value = MainDt.Rows[j]["DesignationName"].ToString();
                        GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(MainDt.Rows[j]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                        GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(MainDt.Rows[j]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");

                }
            }
            if (Convert.ToInt32(TxtPageNo.Text) > 1)
            {
                int a = (m * 2);
                if (a > n && n == MainDt.Rows.Count)
                {
                    m = m + 0;
                }
                else if (n == MainDt.Rows.Count)
                {
                    m = (n % m);
                    m = n - m;
                    if (m == s && n == s)
                    {
                        m = n - Convert.ToInt32(CmbPageSize.Text);
                    }
                }
                else
                {
                    m = n - Convert.ToInt32(CmbPageSize.Text);
                }
                for (int j = 0; (m < (n)); j++)
                {
              
                    GrdLeaveRequest.Rows.Add();
                    GrdLeaveRequest.Rows[j].Cells[0].Value = MainDt.Rows[m]["SlNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[1].Value = MainDt.Rows[m]["LeaveRequestNo"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[2].Value = Convert.ToDateTime(MainDt.Rows[m]["LeaveRequestDate"].ToString()).ToString("dd/MM/yyyy");
                   // GrdLeaveRequest.Rows[j].Cells[3].Value = MainDt.Rows[m]["LeaveType"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[3].Value = MainDt.Rows[m]["EmployeeCode"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[4].Value = MainDt.Rows[m]["EmployeeName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[5].Value = MainDt.Rows[m]["DepartmentName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[6].Value = MainDt.Rows[m]["DesignationName"].ToString();
                    GrdLeaveRequest.Rows[j].Cells[7].Value = Convert.ToDateTime(MainDt.Rows[m]["LeaveFrom"].ToString()).ToString("dd/MM/yyyy");
                    GrdLeaveRequest.Rows[j].Cells[8].Value = Convert.ToDateTime(MainDt.Rows[m]["LeaveTo"].ToString()).ToString("dd/MM/yyyy");
                    m++;

                }
            }
        }




    }
}

