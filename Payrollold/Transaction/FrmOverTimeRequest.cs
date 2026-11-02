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
    public partial class FrmOverTimeRequest : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true, FlagChk = true;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmOverTimeRequest()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_OTRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtOTFormNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtRequestDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
        }

        private void FrmOverTimeRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdOTProject);
                SW.SWRowHeaderNo(GrdOTProject);
                SW.SWGridColor(GrdOTForm);
                SW.SWRowHeaderNo(GrdOTForm);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                TxtOTDate.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOverTimeRequest_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmOverTimeRequest_FormClosing(object sender, FormClosingEventArgs e)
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertOT(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertOT(StrFlagtype);
            }
        }

        private void InsertOT(String Type)
        {
            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataRow Datarow = null;

            Data.Columns.Add(new DataColumn("OTFormNo", typeof(string)));
            Data.Columns.Add(new DataColumn("ProjectCode", typeof(string)));
            Data.Columns.Add(new DataColumn("OTHours", typeof(string)));
            Data.Columns.Add(new DataColumn("Reason", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_OTRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtOTFormNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }

            for (int i = 0; i < GrdOTProject.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["OTFormNo"] = TxtOTFormNo.Text + '/' + TxtAccountYear.Text;
                Datarow["ProjectCode"] = GrdOTProject.Rows[i].Cells[0].Value;
                Datarow["OTHours"] = Convert.ToDateTime(GrdOTProject.Rows[i].Cells[2].Value).ToString("HH:mm");
                Datarow["Reason"] = GrdOTProject.Rows[i].Cells[3].Value;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate = Data;
            }
            DataTable dt = new DataTable();

            String ApprovedType="";
            if(RdBtnPrior.Checked==true)
            {
                ApprovedType="Prior Approval";
            }
            else
            {
                ApprovedType="Emergency Purpose";
            }

            dt = BL.OTForm(TxtOTFormNo.Text + '/' + TxtAccountYear.Text, TxtRequestDate.Text, TxtAccountYear.Text,
                TxtOTFormNo.Text.Substring(3, 4), TxtEmployeeCode.Text, TxtOTDate.Text, TxtHoursWorked.Text,
                richTxtDescription.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),
                Type, ApprovedType, CmbCompansationType.Text, DataAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlagChk = false;
                GrdOTProject.Rows.Clear();
                FlagChk = true;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                TxtOTDate.Focus();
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
                    if (SW.ChkReverseData("This Request", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdOTProject))
                    {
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlagChk = false;
                    GrdOTProject.Rows.Clear();
                    FlagChk = true;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    CodeGen();
                    TxtOTDate.Focus();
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
                case "OTForm":
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "", Where = "Where";
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "Select Distinct OTFormNo,RequestDate From Tbl_OTRequest Where EmployeeCode='" + EmployeeCode + "' and AccountYear='"+ MdlAuto .StrAccYear +"'";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct OTFormNo,RequestDate From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'and AccountYear='" + MdlAuto.StrAccYear + "'";
                    }
                    SW.SWComSearch(StrSql, "OTForm", "OTFormNo", "RequestDate", this, "" + Where + "", "OT Form No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Project":
                    SW.SWComSearch("Select Distinct A.ProjectCode,B.ProjectName From Tbl_DailyTimeSheetDt A,ViwProjectMaster B,Tbl_DailyTimeSheetHt C Where A.ProjectCode=B.ProjectCode And A.EntryNo=C.EntryNo And C.WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' And C.EmployeeCode='" + TxtEmployeeCode.Text + "'", "Project", "A.ProjectCode", "B.ProjectName", this, "Where", "Project Code", "Project Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "OTForm":
                    TxtSOTFormNo.Text = FrmView.listvar;
                    break;
                case "Project":
                    int RowCount = GrdOTProject.RowCount;
                    if (SW.SWGridCheckReapted(GrdOTProject, FrmView.listvar, 0))
                    {
                        if ((GrdOTProject.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdOTProject.RowCount;
                            GrdOTProject.Rows.Add();
                            GrdOTProject.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdOTProject.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdOTProject.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdOTProject.CurrentCell = GrdOTProject.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            RowCount = GrdOTProject.RowCount;
                            GrdOTProject.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdOTProject.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdOTProject.CurrentRow.Cells[2].Selected = true;
                            GrdOTProject.CurrentCell = GrdOTProject.CurrentRow.Cells[2];
                        }
                    }
                    else
                    {
                        MessageBox.Show("Project Code Already Exists", SW.strCompanyName);
                    }
                    break;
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
                            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSOTFormNo.Text == "")
                            {
                                StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            else if (TxtSOTFormNo.Text != "")
                            {
                                StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and OTFormNo='" + TxtSOTFormNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            cmd = new SqlCommand(StrSql, con);
                            TheReader = cmd.ExecuteReader();
                            int row = 0;
                            GrdOTForm.Rows.Clear();
                            if (TheReader.HasRows)
                            {
                                while (TheReader.Read())
                                {
                                    GrdOTForm.Rows.Add();
                                    GrdOTForm.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
                                    GrdOTForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdOTForm.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdOTForm.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
                                    row += 1;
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
            finally
            {
                TheReader.Close();
                con.Close();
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
                            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                            String StrSql = "";
                            con = SW.SwotConnection();
                            con.Open();
                            if (TxtSOTFormNo.Text == "")
                            {
                                StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            else if (TxtSOTFormNo.Text != "")
                            {
                                StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and OTFormNo='" + TxtSOTFormNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc";
                            }
                            cmd = new SqlCommand(StrSql, con);
                            TheReader = cmd.ExecuteReader();
                            int row = 0;
                            GrdOTForm.Rows.Clear();
                            if (TheReader.HasRows)
                            {
                                while (TheReader.Read())
                                {
                                    GrdOTForm.Rows.Add();
                                    GrdOTForm.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
                                    GrdOTForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdOTForm.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdOTForm.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
                                    row += 1;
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
            finally
            {
                TheReader.Close();
                con.Close();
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

        private void TxtSOTFormNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OTForm");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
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

        private void TxtSResignationNo_Enter(object sender, EventArgs e)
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
                SW.VisibleF1Hlp(TxtSOTFormNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSResignationNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("OTForm");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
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

        private void TxtSResignationNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OTForm");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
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

        private void TxtSResignationNo_Leave(object sender, EventArgs e)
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

        private void TxtSResignationNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSOTFormNo.Text != "")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    if (TxtTo.Text == "" && TxtFrom.Text == "")
                    {
                        StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where OTFormNo='" + TxtSOTFormNo.Text + "' and EmployeeCode='" + EmployeeCode + "' order by OTFormNo Desc";
                    }
                    else if (TxtTo.Text != "" && TxtFrom.Text != "")
                    {
                        StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where OTFormNo='" + TxtSOTFormNo.Text + "' and RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)  and EmployeeCode='" + EmployeeCode + "' order by OTFormNo Desc";
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    GrdOTForm.Rows.Clear();
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdOTForm.Rows.Add();
                            GrdOTForm.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
                            GrdOTForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdOTForm.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdOTForm.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
                            row += 1;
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
                FlagChk = false;
                GrdOTProject.Rows.Clear();
                FlagChk = true;
                SW.SWCntrlsClear(this);
                CodeGen();
                FillGrid();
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

        private void GrdResignationForm_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOTForm.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdOTForm.CurrentCell.ColumnIndex == 4)
                    {
                        FrmOverTimeRequest_Activated("", e);
                        StrAction = "Update";
                        DisplayHtTable(Convert.ToString(GrdOTForm.CurrentRow.Cells[0].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdOTForm.CurrentRow.Cells[0].Value), "SelectDt");
                        TpOverTimeForm.SelectedTab = Add;
                        TxtSOTFormNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdOTForm.CurrentCell.ColumnIndex == 5)
                    {
                        FrmOverTimeRequest_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_OTApproval", "OTFormNo", Convert.ToString(GrdOTForm.CurrentRow.Cells[0].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectOT(Convert.ToString(GrdOTForm.CurrentRow.Cells[0].Value), "Delete");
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
                            FillGrid();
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void GrdResignationForm_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOTForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdResignationForm_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOTForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpResignationForm_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpOverTimeForm.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);
                    //FillGrid();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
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
            finally
            {
                //TheReader.Close();
                //con.Close();
            }
        }

        private void FillGrid()
        {
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            GrdOTForm.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where AccountYear='"+MdlAuto .StrAccYear +"' and EmployeeCode='" + EmployeeCode + "' order by RequestDate Desc", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdOTForm.Rows.Add();
                    GrdOTForm.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
                    GrdOTForm.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdOTForm.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdOTForm.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
                    row += 1;
                }
            }
        }

        public void DisplayHtTable(String OTFormNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectOT(OTFormNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    String[] StrLeaveRequestNo = SelectDtData.Rows[i]["OTFormNo"].ToString().Split('/');
                    TxtOTFormNo.Text = StrLeaveRequestNo[0];
                    TxtAccountYear.Text = StrLeaveRequestNo[1];
                    TxtRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    TxtOTDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["OTDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtHoursWorked.Text = SelectDtData.Rows[i]["HoursWorked"].ToString();
                    richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString();
                    if (SelectDtData.Rows[i]["ApprovalType"].ToString() == "Prior Approval")
                    {
                        RdBtnPrior.Checked = true;
                    }
                    else
                    {
                        RdBtnEmergency.Checked = true;
                    }
                    CmbCompansationType.Text = SelectDtData.Rows[i]["CompensationType"].ToString();
                }
            }
        }

        public void DisplayDtTable(String OTFormNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectOT(OTFormNo, Type);
            GrdOTProject.Rows.Clear();
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdOTProject.Rows.Add();
                    GrdOTProject.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ProjectCode"].ToString();
                    GrdOTProject.Rows[i].Cells[1].Value = SW.SWGet_Name("ProjectName", "ViwProjectMaster", "ProjectCode", SelectDtData.Rows[i]["ProjectCode"].ToString());
                    GrdOTProject.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["OTHours"].ToString();
                    GrdOTProject.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Reason"].ToString();
                }
            }
        }

        private void TxtOTDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS1, LblDate, 0);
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

        private void TxtOTDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtOTDate);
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

        private void TxtOTDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtOTDate.Text != "")
                {
                    if (TxtOTDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtOTDate.Text);
                        TxtOTDate.Clear();
                        TxtOTDate.Focus();
                    }
                    int Count = 0;
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Select COUNT(*) COUNT From Tbl_DailyTimeSheetHt Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "'", con);
                    TheReader = cmd.ExecuteReader();
                    while (TheReader.Read())
                    {
                        if (TheReader["COUNT"] == DBNull.Value)
                        {
                            Count = 0;
                        }
                        else
                        {
                            Count = Convert.ToInt32(TheReader["COUNT"].ToString());
                        }
                    }
                    TheReader.Close();
                    con.Close();
                    if (Count < 1)
                    {
                        MessageBox.Show("Time Sheet not allow for this date", CompanyName);
                        TxtOTDate.Clear();
                        TxtOTDate.Focus();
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
                TxtOTDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtOTDate.Text != "" && TxtOTDate.Text.Length == 10)
                {
                    int Count = 0;
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("Select COUNT(*) COUNT From Tbl_DailyTimeSheetHt Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' and EmployeeCode='"+TxtEmployeeCode.Text+"'", con);
                    TheReader = cmd.ExecuteReader();
                    while (TheReader.Read())
                    {
                        if (TheReader["COUNT"] == DBNull.Value)
                        {
                            Count = 0;
                        }
                        else
                        {
                            Count = Convert.ToInt32(TheReader["COUNT"].ToString());
                        }
                    }
                    TheReader.Close();
                    con.Close();
                    if (Count < 1)
                    {
                        MessageBox.Show("Time Sheet not allow for this date", CompanyName);
                        TxtOTDate.Clear();
                        TxtOTDate.Focus();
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

        private void TxtHoursWorked_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //SW.SWNumeric(TxtHoursWorked.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtHoursWorked_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtHoursWorked.Text != "")
                {
                    Double OtHours = 0.00;
                    String OldOtHours = "0.00";
                    OldOtHours = SW.SWGet_Name("HoursWorked", "Tbl_OTRequest", "OTFormNo", TxtOTFormNo.Text + '/' + TxtAccountYear.Text);
                    if (OldOtHours == "" || OldOtHours == null)
                    {
                        OldOtHours = "0.00";
                    }
                    string qry = null;
                    con = SW.SwotConnection();
                    con.Open();
                    qry = "select Ot from ViwOTHours Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' and EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    cmd = new SqlCommand(qry, con);
                    TheReader = cmd.ExecuteReader();
                    if (TheReader.Read())
                    {
                        if (Convert.ToString(TheReader[0].ToString()) == null || Convert.ToString(TheReader[0].ToString()) == "")
                        {
                            OtHours = 0.00;
                        }
                        else
                        {
                            OtHours = Convert.ToDouble(TheReader[0].ToString());
                        }
                        if (OtHours < 0.83)
                        {
                            OtHours = 0.00;
                        }
                        else if (OtHours >= 0.83 && OtHours < 1.83)
                        {
                            OtHours = 1;
                        }
                        else if (OtHours >= 1.83 && OtHours < 2.83)
                        {
                            OtHours = 2;
                        }
                        else if (OtHours >= 2.83 && OtHours < 3.83)
                        {
                            OtHours = 3;
                        }
                        else if (OtHours >= 3.83 && OtHours < 4.83)
                        {
                            OtHours = 4;
                        }
                        else if (OtHours >= 4.83 && OtHours < 5.83)
                        {
                            OtHours = 5;
                        }
                        else if (OtHours >= 5.83 && OtHours < 6.83)
                        {
                            OtHours = 6;
                        }
                        else if (OtHours >= 6.83 && OtHours < 7.83)
                        {
                            OtHours = 7;
                        }
                        else if (OtHours >= 7.83 && OtHours < 8.83)
                        {
                            OtHours = 8;
                        }
                        else if (OtHours >= 8.83 && OtHours < 9.83)
                        {
                            OtHours = 9;
                        }
                        else if (OtHours >= 9.83 && OtHours < 10.83)
                        {
                            OtHours = 10;
                        }
                        else if (OtHours >= 10.83 && OtHours < 11.83)
                        {
                            OtHours = 11;
                        }
                        else if (OtHours >= 11.83 && OtHours < 12.83)
                        {
                            OtHours = 12;
                        }
                        else if (OtHours >= 12.83 && OtHours < 13.83)
                        {
                            OtHours = 13;
                        }
                        else if (OtHours >= 13.83 && OtHours < 14.83)
                        {
                            OtHours = 14;
                        }
                        else if (OtHours >= 14.83 && OtHours < 15.83)
                        {
                            OtHours = 15;
                        }
                        else if (OtHours >= 15.83 && OtHours < 16.83)
                        {
                            OtHours = 16;
                        }
                        else if (OtHours >= 16.83 && OtHours < 17.83)
                        {
                            OtHours = 17;
                        }
                        else if (OtHours >= 17.83 && OtHours < 18.83)
                        {
                            OtHours = 18;
                        }
                        else if (OtHours >= 18.83 && OtHours < 19.83)
                        {
                            OtHours = 19;
                        }
                        else if (OtHours >= 19.83 && OtHours < 20.83)
                        {
                            OtHours = 20;
                        }
                        else if (OtHours >= 20.83 && OtHours < 21.83)
                        {
                            OtHours = 21;
                        }
                        else if (OtHours >= 21.83 && OtHours < 22.83)
                        {
                            OtHours = 22;
                        }
                        else if (OtHours >= 22.83 && OtHours < 23.83)
                        {
                            OtHours = 23;
                        }
                        else if (OtHours >= 23.83)
                        {
                            OtHours = 24;
                        }
                    }
                    TheReader.Close();
                    con.Close();
                    if (FlagChk == true)
                    {
                        if (Convert.ToDouble(TxtHoursWorked.Text) > (OtHours + Convert.ToDouble(OldOtHours)))
                        {
                            MessageBox.Show("OT Claim can not be grater then OT Hours:" + OtHours, CompanyName);
                            TxtHoursWorked.Text = "";
                            for (int i = 0; i < GrdOTProject.RowCount - 1; i++)
                            {
                                GrdOTProject.Rows[i].Cells[2].Value = "00:00";
                            }
                        }
                        else
                        {
                            TxtHoursWorked.Text = Math.Round(Convert.ToDouble(TxtHoursWorked.Text), 0).ToString();
                        }
                    }
                }
                if (TxtHoursWorked.Text != "")
                {
                    if (Convert.ToDouble(TxtHoursWorked.Text) < 8)
                    {
                        CmbCompansationType.Text = "Paid Over Time";
                    }
                    else
                    {
                        CmbCompansationType.Text = "Compensatory Time Off";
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

        private void CmbCompansationType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtHoursWorked.Text != "")
                {
                    if (Convert.ToDouble(TxtHoursWorked.Text) < 8)
                    {
                        if (CmbCompansationType.Text == "Compensatory Time Off")
                        {
                            MessageBox.Show("Less then 8 Hours allow Paid Over Time only", CompanyName);
                            CmbCompansationType.Text = "Paid Over Time";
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

        private void TxtHoursWorked_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtOTDate.Text == "")
                {
                    MessageBox.Show("Enter OT Date", CompanyName);
                    TxtOTDate.Focus();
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

        private void TxtHoursWorked_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtHoursWorked.Text != "")
                //{
                //    Double OtHours = 0.00;
                //    string qry = null;
                //    con.Open();
                //    qry = "select Ot from ViwOTHours Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' and EmployeeCode='" + TxtEmployeeCode.Text + "'";
                //    cmd = new SqlCommand(qry, con);
                //    TheReader = cmd.ExecuteReader();
                //    if (TheReader.Read())
                //    {
                //        if (Convert.ToString(TheReader[0].ToString()) == null || Convert.ToString(TheReader[0].ToString()) == "")
                //        {
                //            OtHours = 0.00;
                //        }
                //        else
                //        {
                //            OtHours = Convert.ToDouble(TheReader[0].ToString());
                //        }
                //        if (OtHours < 0.92)
                //        {
                //            OtHours = 0.00;
                //        }
                //        else if (OtHours >= 0.92 && OtHours < 1.92)
                //        {
                //            OtHours = 1;
                //        }
                //        else if (OtHours >= 1.92 && OtHours < 2.92)
                //        {
                //            OtHours = 2;
                //        }
                //        else if (OtHours >= 2.92 && OtHours < 3.92)
                //        {
                //            OtHours = 3;
                //        }
                //        else if (OtHours >= 3.92 && OtHours < 4.92)
                //        {
                //            OtHours = 4;
                //        }
                //        else if (OtHours >= 4.92 && OtHours < 5.92)
                //        {
                //            OtHours = 5;
                //        }
                //        else if (OtHours >= 5.92 && OtHours < 6.92)
                //        {
                //            OtHours = 6;
                //        }
                //        else if (OtHours >= 6.92 && OtHours < 7.92)
                //        {
                //            OtHours = 7;
                //        }
                //        else if (OtHours >= 7.92 && OtHours < 8.92)
                //        {
                //            OtHours = 8;
                //        }
                //        else if (OtHours >= 8.92 && OtHours < 9.92)
                //        {
                //            OtHours = 9;
                //        }
                //        else if (OtHours >= 9.92 && OtHours < 10.92)
                //        {
                //            OtHours = 10;
                //        }
                //        else if (OtHours >= 10.92 && OtHours < 11.92)
                //        {
                //            OtHours = 11;
                //        }
                //        else if (OtHours >= 11.92 && OtHours < 12.92)
                //        {
                //            OtHours = 12;
                //        }
                //        else if (OtHours >= 12.92 && OtHours < 13.92)
                //        {
                //            OtHours = 13;
                //        }
                //        else if (OtHours >= 13.92 && OtHours < 14.92)
                //        {
                //            OtHours = 14;
                //        }
                //        else if (OtHours >= 14.92 && OtHours < 15.92)
                //        {
                //            OtHours = 15;
                //        }
                //        else if (OtHours >= 15.92 && OtHours < 16.92)
                //        {
                //            OtHours = 16;
                //        }
                //        else if (OtHours >= 16.92 && OtHours < 17.92)
                //        {
                //            OtHours = 17;
                //        }
                //        else if (OtHours >= 17.92 && OtHours < 18.92)
                //        {
                //            OtHours = 18;
                //        }
                //        else if (OtHours >= 18.92 && OtHours < 19.92)
                //        {
                //            OtHours = 19;
                //        }
                //        else if (OtHours >= 19.92 && OtHours < 20.92)
                //        {
                //            OtHours = 20;
                //        }
                //        else if (OtHours >= 20.92 && OtHours < 21.92)
                //        {
                //            OtHours = 21;
                //        }
                //        else if (OtHours >= 21.92 && OtHours < 22.92)
                //        {
                //            OtHours = 22;
                //        }
                //        else if (OtHours >= 22.92 && OtHours < 23.92)
                //        {
                //            OtHours = 23;
                //        }
                //        else if (OtHours >= 23.92)
                //        {
                //            OtHours = 24;
                //        }
                //    }
                //    TheReader.Close();
                //    con.Close();
                //    if (Convert.ToDouble(TxtHoursWorked.Text) > OtHours)
                //    {
                //        MessageBox.Show("OT Claim can not be grater then OT Hours:" + OtHours, CompanyName);
                //        TxtHoursWorked.Text = "";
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

        private void GrdOTProject_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOTProject.CurrentCell.ColumnIndex == 0)
                {
                    if (TxtOTDate.Text != "")
                    {
                        Callsearch("Project");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Enter OT Date", CompanyName);
                        TxtOTDate.Focus();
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

        private void GrdOTProject_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdOTProject.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdOTProject.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;

                if (Convert.ToString(GrdOTProject.CurrentRow.Cells[0].Value) == "" || GrdOTProject.CurrentRow.Cells[0].Value == null)
                {
                    GrdOTProject.CurrentRow.Cells[2].ReadOnly = true;
                    GrdOTProject.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdOTProject.CurrentRow.Cells[2].ReadOnly = false;
                    GrdOTProject.CurrentRow.Cells[3].ReadOnly = false;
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

        private void GrdOTProject_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOTProject_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int IntTotalHours = 0, IntTotalMin = 0;
                String StrTotalHours = "00:00", StrTotalMin = "00:00", StrTotalOTHours = "00:00";
                for (int i = 0; i < GrdOTProject.RowCount - 1; i++)
                {
                    int IntDecimalPlace;
                    String StrWorkedTime = Convert.ToDateTime(GrdOTProject.Rows[i].Cells[2].Value).ToString("HH:mm");
                    string[] ArrWorkedTime = StrWorkedTime.Split(':');
                    IntDecimalPlace = Convert.ToInt16(ArrWorkedTime[1]);
                    if (Convert.ToDouble(ArrWorkedTime[0]) > 24)
                    {
                        MessageBox.Show("Worked Hours can not be greater then 24 Hours", SW.strCompanyName);
                        GrdOTProject.Rows[i].Cells[2].Value = "";
                        return;
                    }
                    IntTotalMin = IntTotalMin + IntDecimalPlace;
                    IntTotalHours = IntTotalHours + Convert.ToInt16(ArrWorkedTime[0]);
                    if (IntTotalMin > 59)
                    {
                        IntTotalHours = IntTotalHours + IntTotalMin / 60;
                        IntTotalMin = IntTotalMin % 60;
                    }
                    if (IntTotalHours > 24)
                    {
                        MessageBox.Show("Total Worked Hours can not be greater then 24 Hours", SW.strCompanyName);
                        GrdOTProject.Rows[i].Cells[2].Value = "00:00";
                        IntTotalHours = IntTotalHours - Convert.ToInt16(ArrWorkedTime[0]);
                        return;
                    }
                    if (IntTotalHours.ToString().Length == 1)
                    {
                        StrTotalHours = Convert.ToString(String.Format("{0:D2}", IntTotalHours));
                    }
                    else
                    {
                        StrTotalHours = IntTotalHours.ToString();
                    }
                    if (IntTotalMin.ToString().Length == 1)
                    {
                        StrTotalMin = Convert.ToString(String.Format("{0:D2}", IntTotalMin));
                    }
                    else
                    {
                        StrTotalMin = IntTotalMin.ToString();
                    }
                    if (IntTotalMin > 0)
                    {
                        StrTotalOTHours = StrTotalHours.ToString() + ":" + StrTotalMin.ToString();
                    }
                    else
                    {
                        StrTotalOTHours = StrTotalHours.ToString() + ":00";
                    }
                    TxtHoursWorked.Text = (Convert.ToDouble(StrTotalOTHours.Substring(0, 2)) + Math.Round((Convert.ToDouble(StrTotalOTHours.Substring(3, 2)) / 60), 2)).ToString();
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

        private void GrdOTProject_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdOTProject, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdOTProject.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtOTDate.Text != "")
                        {
                            Callsearch("Project");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Enter OT Date", CompanyName);
                            TxtOTDate.Focus();
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdOTProject);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdOTProject.Rows.Insert(GrdOTProject.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdOTProject);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOTProject_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdOTProject.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtOTDate.Text != "")
                    {
                        Callsearch("Project");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTForm");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Enter OT Date", CompanyName);
                        TxtOTDate.Focus();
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

        private void GrdOTProject_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOTProject);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOTProject_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOTProject);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOTDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtOTDate.Text.Length == 10)
                {
                    if (StrAction == "Save")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry2 = "Select COUNT(*) From Tbl_Attendance Where EmployeeCode='" + TxtEmployeeCode.Text + "' And AttendanceDate>'" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' And AttendanceStatus='Present'";
                        SqlCommand cmd = new SqlCommand(qry2, con);
                        int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                        con.Close();
                        Double Count = 0;
                        if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request") == "")
                        {
                            Count = 0;
                        }
                        else
                        {
                            Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "OT Request"));
                        }
                        if (_Counts > Count)
                        {
                            MessageBox.Show("OT Request for " + TxtOTDate.Text + " should be applied with in " + Count + " working days", CompanyName);
                            TxtOTDate.Clear();
                            TxtOTDate.Focus();
                            return;
                        }
                    }
                    else
                    {
                        if (TxtOTFormNo.Text != "")
                        {
                            String OldOTDate = Convert.ToDateTime(SW.SWGet_Name("OTDate", "Tbl_OTRequest", "OTFormNo", TxtOTFormNo.Text + '/' + TxtAccountYear.Text)).ToString("dd/MM/yyyy");
                            if (OldOTDate != TxtOTDate.Text)
                            {
                                con = SW.SwotConnection();
                                con.Open();
                                string qry2 = "Select COUNT(*) From Tbl_Attendance Where EmployeeCode='" + TxtEmployeeCode.Text + "' And AttendanceDate>'" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' And AttendanceStatus='Present'";
                                SqlCommand cmd = new SqlCommand(qry2, con);
                                int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                                con.Close();
                                Double Count = 0;
                                if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request") == "")
                                {
                                    Count = 0;
                                }
                                else
                                {
                                    Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "OT Request"));
                                }
                                if (_Counts > Count)
                                {
                                    MessageBox.Show("OT Request for " + TxtOTDate.Text + " should be applied with in " + Count + " working days", CompanyName);
                                    TxtOTDate.Clear();
                                    TxtOTDate.Focus();
                                    return;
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

        private void FrmOverTimeRequest_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "OT Form", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsProfile", "Parent", "OT Form", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
