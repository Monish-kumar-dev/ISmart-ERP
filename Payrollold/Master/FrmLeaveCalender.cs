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
    public partial class FrmLeaveCalender : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();





        public FrmLeaveCalender()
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

        private void FrmLeaveCalender_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLeaveCalender);
                SW.SWRowHeaderNo(GrdLeaveCalender);
                SW.SWGridColor(GrdSLeaveCalender);
                SW.SWRowHeaderNo(GrdSLeaveCalender);
                SW.SetFunctionalrights("HR", "Leave Calendar");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectLeaveCalender("", "CalendarYearAutoComplete","");
                SW.SWSetAutoCompleteTextBox(TxtCalenderYear, DtSelect);
                //*****//
               // FillGrid();
                TxtCalenderYear.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveCalender_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLeaveCalender_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Leave Calendar");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "LeaveCalenderYear":
                    SW.SWComSearch("select distinct LeaveCalanderYear from Tbl_LeaveCalender", "LeaveCalenderYear", "LeaveCalanderYear", "", this, "", "Leave Calander Year", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Description":
                    SW.SWComSearch("select distinct Description from Tbl_LeaveCalender", "Description", "Description", "", this, "", "Description", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LeaveCalenderYear":
                    TxtSCalenderYear.Text = FrmView.listvar;
                    break;
                case "Description":
                    int RowCount = GrdLeaveCalender.RowCount;
                    if ((GrdLeaveCalender.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdLeaveCalender, FrmView.listvar, 0))
                        {
                            RowCount = GrdLeaveCalender.RowCount;
                            GrdLeaveCalender.Rows.Add();
                            GrdLeaveCalender.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdLeaveCalender.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdLeaveCalender.CurrentCell = GrdLeaveCalender.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdLeaveCalender, FrmView.listvar, 0))
                        {
                            RowCount = GrdLeaveCalender.RowCount;
                            GrdLeaveCalender.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdLeaveCalender.CurrentRow.Cells[1].Selected = true;
                            GrdLeaveCalender.CurrentCell = GrdLeaveCalender.CurrentRow.Cells[1];
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LeaveCalanderYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData.Columns.Add(new DataColumn("LeaveType", typeof(String)));
            DtData.Columns.Add(new DataColumn("LeaveDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("DayName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdLeaveCalender.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["LeaveCalanderYear"] = Convert.ToInt32(TxtCalenderYear.Text);
                DRow["Description"] = Convert.ToString(GrdLeaveCalender.Rows[i].Cells[0].Value);
                DRow["LeaveType"] = Convert.ToString(GrdLeaveCalender.Rows[i].Cells[1].Value);
                DRow["LeaveDate"] = Convert.ToDateTime(GrdLeaveCalender.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy");
                DRow["DayName"] = Convert.ToString(GrdLeaveCalender.Rows[i].Cells[3].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.LeaveCalender(Convert.ToInt32(TxtCalenderYear.Text), Type, DtAllocate, Txtstate.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdLeaveCalender.Rows.Clear();
                SW.SetFunctionalrights("HR", "Leave Calendar");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectLeaveCalender("", "CalendarYearAutoComplete","");
                SW.SWSetAutoCompleteTextBox(TxtCalenderYear, DtSelect);
                FillGrid();
                //*****//
                TxtCalenderYear.Focus();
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
                }
                if (TxtCalenderYear.Text == "")
                {
                    MessageBox.Show("Calender Year should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCalenderYear.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdLeaveCalender))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Leave Calendar");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdLeaveCalender.Rows.Clear();
                    StrAction = "Save";
                    TxtCalenderYear.Focus();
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

        private void TxtCalenderYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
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

        private void TxtCalenderYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtCalenderYear.Text, e);
                }
                else if (StrAction == "Update")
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

        private void TxtCalenderYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCalenderYear.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_LeaveCalender", "LeaveCalanderYear", TxtCalenderYear.Text) == false)
                        {
                            TxtCalenderYear.Text = "";
                            TxtCalenderYear.Focus();
                        }
                        else
                        {
                            if (TxtCalenderYear.Text.Length < 4)
                            {
                                MessageBox.Show("Enter Valid Year", SW.strCompanyName);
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

        private void GrdLeaveCalender_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (TxtCalenderYear.Text != "")
                {
                    if (GrdLeaveCalender.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Description");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                        FrmV.ShowDialog(this);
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

        private void GrdLeaveCalender_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (TxtCalenderYear.Text != "")
                {
                    if (GrdLeaveCalender.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp1.Visible = true;
                    }
                    if (GrdLeaveCalender.RowCount > 1)
                    {
                        LblDeleteRow.Visible = true;
                    }
                    else
                    {
                        LblDeleteRow.Visible = false;
                    }
                    LblInsertRow.Visible = true;
                    for (int i = 0; i < GrdLeaveCalender.RowCount - 1; i++)
                    {
                        String Year;
                        Year = TxtCalenderYear.Text;
                        String DateYear = "";
                        if (Convert.ToString(GrdLeaveCalender.Rows[i].Cells[2].Value) != "" && GrdLeaveCalender.Rows[i].Cells[2].Value != null && Convert.ToString(GrdLeaveCalender.Rows[i].Cells[2].Value) != "01/01/2013 12:00:00 AM")
                        {
                            DateYear = Convert.ToDateTime(GrdLeaveCalender.Rows[i].Cells[2].Value).ToString("yyyy");
                            String DayName = "";
                            DayName = Convert.ToDateTime(GrdLeaveCalender.Rows[i].Cells[2].Value).DayOfWeek.ToString();
                            GrdLeaveCalender.Rows[i].Cells[3].Value = DayName;
                        }
                        if (DateYear != Year && DateYear != "" && DateYear != "0001")
                        {
                            MessageBox.Show("Leave Calender Year:" + Year, SW.strCompanyName);
                            GrdLeaveCalender.Rows[i].Cells[2].Value = "";
                            GrdLeaveCalender.Rows[i].Cells[3].Value = "";
                        }
                    }
                }
                if (TxtCalenderYear.Text != "")
                {
                    GrdLeaveCalender.CurrentRow.Cells[0].ReadOnly = false;
                }
                else
                {
                    GrdLeaveCalender.CurrentRow.Cells[0].ReadOnly = true;
                }

                if (Convert.ToString(GrdLeaveCalender.CurrentRow.Cells[0].Value) == "" || GrdLeaveCalender.CurrentRow.Cells[0].Value == null)
                {
                    GrdLeaveCalender.CurrentRow.Cells[1].ReadOnly = true;
                    GrdLeaveCalender.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdLeaveCalender.CurrentRow.Cells[1].ReadOnly = false;
                    GrdLeaveCalender.CurrentRow.Cells[2].ReadOnly = false;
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

        private void GrdLeaveCalender_CellLeave(object sender, DataGridViewCellEventArgs e)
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

        private void GrdLeaveCalender_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLeaveCalender, 0, 13);
                }
                if (TxtCalenderYear.Text != "")
                {
                    if (e.KeyCode == Keys.F1)
                    {
                        if (GrdLeaveCalender.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Description");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (e.KeyCode == Keys.F2)
                    {
                        SW.STRowDelete(GrdLeaveCalender);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdLeaveCalender.Rows.Insert(GrdLeaveCalender.CurrentRow.Index, DataGrid);
                    }
                }
                SW.SWRowHeaderNo(GrdLeaveCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveCalender_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtCalenderYear.Text != "")
                {
                    if (GrdLeaveCalender.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Description");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                        FrmV.ShowDialog(this);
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

        private void GrdLeaveCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCalenderYear_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LeaveCalenderYear");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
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

        private void TxtSCalenderYear_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSCalenderYear, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCalenderYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LeaveCalenderYear");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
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

        private void TxtSCalenderYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LeaveCalenderYear");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                    FrmV.ShowDialog(this);
                }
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

        private void TxtSCalenderYear_Leave(object sender, EventArgs e)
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

        private void TxtSCalenderYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCalenderYear.Text != "")
                {
                    //GrdSLeaveCalender.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectLeaveCalender(TxtSCalenderYear.Text, "EditFill","");
                    if (SelectDtData.Rows.Count > 0)
                    {
                        GrdSLeaveCalender.AutoGenerateColumns = false;
                        GrdSLeaveCalender.DataSource = SelectDtData;
                        SW.SWRowHeaderNo(GrdSLeaveCalender);

                        //for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        //{
                        //    GrdSLeaveCalender.Rows.Add();
                        //    GrdSLeaveCalender.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["LeaveCalanderYear"].ToString();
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

        private void TbCtrlLeaveCalender_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlLeaveCalender.SelectedTab.Text == "Edit")
                {
                    GrdLeaveCalender.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();

                }
                else if (TbCtrlLeaveCalender.SelectedTab.Text == "Cancel")
                {
                    GrdLeaveCalender.Rows.Clear();

                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCalenderYear.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLeaveCalender_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSLeaveCalender.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSLeaveCalender.CurrentCell.ColumnIndex == 1)
                    {
                        FrmLeaveCalender_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Calendar");
                        StrAction = "Update";
                        TxtCalenderYear.Text = Convert.ToString(GrdSLeaveCalender.CurrentRow.Cells[0].Value);
                        DataTable DtState = new DataTable();
                        DataTable DtState1 = new DataTable();
                        CmpState.Items.Clear();
                        DtState = BL.SelectLeaveCalender("", "SelectState", "");
                        for (int i = 0; i < DtState.Rows.Count; i++)
                        {
                            CmpState.Items.Add(DtState.Rows[i]["StateName"].ToString());
                        }
                      Txtstate.Text= SW.SWGet_Name("State", "Tbl_LeaveCalender", "LeaveCalanderYear", TxtCalenderYear.Text);

                      CmpState.Text = SW.SWGet_Name("StateName", "tbl_state", "StateCode", Txtstate.Text);

                        DisplayDtTable(TxtCalenderYear.Text, "Select");
                        TbCtrlLeaveCalender.SelectedTab = Add;
                        GrdLeaveCalender.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSLeaveCalender.CurrentCell.ColumnIndex == 2)
                    {
                        FrmLeaveCalender_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Calendar");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLeaveCalender(Convert.ToString(GrdSLeaveCalender.CurrentRow.Cells[0].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                //***Auto Complete
                                DataTable DtSelect = new DataTable();
                                DtSelect = BL.SelectLeaveCalender("", "CalendarYearAutoComplete","");
                                SW.SWSetAutoCompleteTextBox(TxtCalenderYear, DtSelect);
                                //*****//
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
        }

        private void GrdSLeaveCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLeaveCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLeaveCalender_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSLeaveCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String CalenderYear, String Type)
        {
            try
            {
                GrdLeaveCalender.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                if (TxtCalenderYear.Text.Length == 4)
                {
                    SelectDtData = BL.SelectLeaveCalender(TxtCalenderYear.Text, Type,"");
                }
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdLeaveCalender.Rows.Add();
                        GrdLeaveCalender.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["Description"].ToString();
                        GrdLeaveCalender.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["LeaveType"].ToString();
                        GrdLeaveCalender.Rows[i].Cells[2].Value = Convert.ToDateTime(SelectDtData.Rows[i]["LeaveDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdLeaveCalender.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["DayName"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdSLeaveCalender.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLeaveCalender("", "EditFill","");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdSLeaveCalender.AutoGenerateColumns = false;
                GrdSLeaveCalender.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdSLeaveCalender);

                //for (int i = 0; i < SelectDtData.Rows.Count; i++)
                //{
                //    GrdSLeaveCalender.Rows.Add();
                //    GrdSLeaveCalender.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["LeaveCalanderYear"].ToString();
                //}
            }
        }


        private void FillGrid1()
        {
            //GrdSLeaveCalender.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectLeaveCalender("", "ShowAll","");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdSLeaveCalender.AutoGenerateColumns = false;
                GrdSLeaveCalender.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdSLeaveCalender);
 
            }
        }

        private void FrmLeaveCalender_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Calender", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Calender", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmpState_Enter(object sender, EventArgs e)
        {
            DataTable DtState = new DataTable();
            DataTable DtState1 = new DataTable();
            CmpState.Items.Clear();
            DtState = BL.SelectLeaveCalender("", "SelectState", "");
            for (int i = 0; i < DtState.Rows.Count; i++)
            {
                CmpState.Items.Add(DtState.Rows[i]["StateName"].ToString());
            }
        }

        private void CmpState_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmpState.Text != "")
            {
                Txtstate.Text = SW.SWGet_Name("StateCode", "Tbl_State", "StateName", CmpState.Text);
                if (TxtCalenderYear.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_LeaveCalender", "LeaveCalanderYear", TxtCalenderYear.Text, "State", Txtstate.Text) == false)
                        {
                            CmpState.SelectedIndex = -1;
                            Txtstate.Clear();
                            CmpState.Focus();

                        }
                        else
                        {
                            if (TxtCalenderYear.Text.Length < 4)
                            {
                                MessageBox.Show("Enter Valid Year", SW.strCompanyName);
                            }
                        }
                    }
                }
            }
        }
    }
}
