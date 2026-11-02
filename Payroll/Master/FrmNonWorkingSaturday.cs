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

namespace SWOT_MFG
{
    public partial class FrmNonWorkingSaturday : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();

       
 
      

        public FrmNonWorkingSaturday()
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

        private void FrmNonWorkingSaturday_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCalender);
                SW.SWRowHeaderNo(GrdCalender);
                SW.SWGridColor(GrdSCalender);
                SW.SWRowHeaderNo(GrdSCalender);
                SW.SetFunctionalrights("HR", "Non Working Saturday");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.GetSaturday("", "CalYearAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCalenderYear, DtSelect);
                //*****//
                FillGrid();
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

        private void FrmNonWorkingSaturday_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmNonWorkingSaturday_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Non Working Saturday");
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
                case "CalenderYear":
                    SW.SWComSearch("select distinct CalanderYear from Tbl_NonWorkingSaturday", "CalenderYear", "CalanderYear", "", this, "", "Calander Year", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    SW.SWComSearch("select distinct Locationcode,LocationName from Tbl_Location ", "Location", "Locationcode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CalenderYear":
                    TxtSCalenderYear.Text = FrmView.listvar;
                    break;
                case "Location":
                    TxtlocationCode.Text = FrmView.listvar;
                    TxtlocationName.Text = FrmView.ListSubVar;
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
            DtData.Columns.Add(new DataColumn("CalanderYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("Date", typeof(String)));
            DtData.Columns.Add(new DataColumn("DayName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Particulars", typeof(String)));
            DtData.Columns.Add(new DataColumn("WorkingOrLeave", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdCalender.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CalanderYear"] = Convert.ToInt32(TxtCalenderYear.Text);
                DRow["Date"] = Convert.ToDateTime(GrdCalender.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                DRow["DayName"] = Convert.ToString(GrdCalender.Rows[i].Cells[1].Value);
                DRow["Particulars"] = Convert.ToString(GrdCalender.Rows[i].Cells[2].Value);
                DRow["WorkingOrLeave"] = Convert.ToString(GrdCalender.Rows[i].Cells[3].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.NonWorkingSaturday(Convert.ToInt32(TxtCalenderYear.Text), Type, DtAllocate, TxtlocationCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdCalender.Rows.Clear();
                SW.SetFunctionalrights("HR", "Non Working Saturday");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.GetSaturday("", "CalYearAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtCalenderYear, DtSelect);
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
                        if (SW.SWGridValidate(GrdCalender))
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
                    SW.SetFunctionalrights("HR", "Non Working Saturday");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdCalender.Rows.Clear();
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

        private void TxtCalenderYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    if (StrAction == "Save")
                    {
                        GrdCalender.Rows.Clear();
                        DataTable DateDtData = new DataTable();
                        if (TxtCalenderYear.Text.Length == 4)
                        {
                            DateDtData = BL.GetSaturday(TxtCalenderYear.Text, "AllsatGet");
                        }
                        if (DateDtData.Rows.Count > 0)
                        {
                            for (int i = 0; i < DateDtData.Rows.Count; i++)
                            {
                                GrdCalender.Rows.Add();
                                GrdCalender.Rows[i].Cells[0].Value = Convert.ToDateTime(DateDtData.Rows[i]["Saturday"].ToString()).ToString("dd/MM/yyyy");
                                GrdCalender.Rows[i].Cells[1].Value = "Saturday";
                                if (DateDtData.Rows[i]["OrderS"].ToString() == "1")
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "First";
                                }
                                else if (DateDtData.Rows[i]["OrderS"].ToString() == "2")
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "Second";
                                }
                                else if (DateDtData.Rows[i]["OrderS"].ToString() == "3")
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "third";
                                }
                                else if (DateDtData.Rows[i]["OrderS"].ToString() == "4")
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "Fourth";
                                }
                                else if (DateDtData.Rows[i]["OrderS"].ToString() == "5")
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "Fifth";
                                }

                                GrdCalender.Rows[i].Cells[3].Value = "Leave";
                            }
                        }
                    }
                }
                else
                {
                    if (StrAction == "Save")
                    {
                        GrdCalender.Rows.Clear();
                        DataTable DateDtData = new DataTable();
                        if (TxtCalenderYear.Text.Length == 4)
                        {
                            DateDtData = BL.GetSaturday(TxtCalenderYear.Text, "Get");
                        }
                        if (DateDtData.Rows.Count > 0)
                        {
                            for (int i = 0; i < DateDtData.Rows.Count; i++)
                            {
                                GrdCalender.Rows.Add();
                                GrdCalender.Rows[i].Cells[0].Value = Convert.ToDateTime(DateDtData.Rows[i]["Saturday"].ToString()).ToString("dd/MM/yyyy");
                                GrdCalender.Rows[i].Cells[1].Value = "Saturday";
                                if (i == 0)
                                {
                                    GrdCalender.Rows[i].Cells[2].Value = "Second";
                                }
                                else
                                {
                                    if (i % 2 != 0)
                                    {
                                        GrdCalender.Rows[i].Cells[2].Value = "Fourth";
                                    }
                                    else
                                    {
                                        GrdCalender.Rows[i].Cells[2].Value = "Second";
                                    }
                                }
                                GrdCalender.Rows[i].Cells[3].Value = "Leave";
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

        private void TxtCalenderYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCalenderYear.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_NonWorkingSaturday", "CalanderYear", TxtCalenderYear.Text) == false)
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

        private void GrdCalender_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCalender.CurrentRow.Cells[0].Value) == "" || GrdCalender.CurrentRow.Cells[0].Value == null)
                {
                    GrdCalender.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdCalender.CurrentRow.Cells[3].ReadOnly = false;
                }
                if (GrdCalender.RowCount > 1 && (Convert.ToString(GrdCalender.CurrentRow.Cells[0].Value) == "" || GrdCalender.CurrentRow.Cells[0].Value == null))
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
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

        private void GrdCalender_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCalender, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (Convert.ToString(GrdCalender.CurrentRow.Cells[0].Value) == "" || GrdCalender.CurrentRow.Cells[0].Value == null)
                    {
                        SW.STRowDelete(GrdCalender);
                    }
                }
                SW.SWRowHeaderNo(GrdCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCalender);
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
                Callsearch("CalenderYear");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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
                        Callsearch("CalenderYear");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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

        private void TxtSCalenderYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CalenderYear");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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
                    GrdSCalender.Rows.Clear();
                    DataTable Dt1 = new DataTable();
                    Dt1 = BL.GetSaturday(TxtSCalenderYear.Text, "EditFill1");
                    if (Dt1.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt1.Rows.Count; i++)
                        {
                            GrdSCalender.Rows.Add();
                            GrdSCalender.Rows[i].Cells[0].Value = Dt1.Rows[i]["CalanderYear"].ToString();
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

        private void TbCtrlLeaveCalender_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlLeaveCalender.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    //TxtCalenderYear.Clear();
                    //TxtSCalenderYear.Clear();
                    //GrdCalender.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCalenderYear.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSCalender_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCalender.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCalender.CurrentCell.ColumnIndex == 1)
                    {
                        FrmNonWorkingSaturday_Activated("", e);
                        SW.SetFunctionalrights("HR", "Non Working Saturday");
                        StrAction = "Update";
                        TxtCalenderYear.Text = Convert.ToString(GrdSCalender.CurrentRow.Cells[0].Value);
                        DisplayDtTable(TxtCalenderYear.Text, "Select");
                        TbCtrlLeaveCalender.SelectedTab = Add;
                        GrdCalender.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCalender.CurrentCell.ColumnIndex == 2)
                    {
                        FrmNonWorkingSaturday_Activated("", e);
                        SW.SetFunctionalrights("HR", "Non Working Saturday");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.GetSaturday(Convert.ToString(GrdSCalender.CurrentRow.Cells[0].Value), "Delete");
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
                                DtSelect = BL.GetSaturday("", "CalYearAutoComplete");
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

        private void GrdSCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCalender);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCalender_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCalender);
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
            GrdCalender.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            if (TxtCalenderYear.Text.Length == 4)
            {
                SelectDtData = BL.GetSaturday(TxtCalenderYear.Text, Type);
            }
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdCalender.Rows.Add();
                    GrdCalender.Rows[i].Cells[0].Value = Convert.ToDateTime(SelectDtData.Rows[i]["Date"].ToString()).ToString("dd/MM/yyyy");
                    GrdCalender.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DayName"].ToString();
                    GrdCalender.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["Particulars"].ToString();
                    GrdCalender.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["WorkingOrLeave"].ToString();
                }
            }
        }

        private void FillGrid()
        {
            GrdSCalender.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.GetSaturday("", "EditFill");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdSCalender.Rows.Add();
                    GrdSCalender.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["CalanderYear"].ToString();
                }
            }         
        }

   
        private void FrmNonWorkingSaturday_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Non - Working Saturday", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Non - Working Saturday", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void LblCalenderYear_Click(object sender, EventArgs e)
        {

        }

        private void LblS1_Click(object sender, EventArgs e)
        {

        }

        private void LblDeleteRow_Click(object sender, EventArgs e)
        {

        }

        private void LblMandatory_Click(object sender, EventArgs e)
        {

        }

        private void GrdCalender_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCalender.CurrentCell.ColumnIndex == 0 && Convert.ToString(GrdCalender.CurrentRow.Cells[0].Value)!="")
            {
                GrdCalender.CurrentRow.Cells[1].Value = Convert.ToDateTime(GrdCalender.CurrentRow.Cells[0].Value.ToString()).ToString("dddd");
                GrdCalender.CurrentRow.Cells[2].Value = WeekDetails(Convert.ToString(Convert.ToDateTime(GrdCalender.CurrentRow.Cells[0].Value.ToString()).ToString("dd")));
                GrdCalender.CurrentRow.Cells[3].Value = "Working";
            }
        }

        private string WeekDetails(string Date)
        {
            double Get = 0.00;
            Get = Convert.ToDouble(Date) / 7;

            if (Get >= 4)
            {
                Date = "Fifth";
            }
            else if (Get >= 3)
            {
                Date = "Fourth";
            }
            else if (Get >= 2)
            {
                Date = "Third";
            }
            else if (Get >= 1)
            {
                Date = "Second";
            }
            else if (Get >= 0)
            {
                Date = "First";
            }

            return Date;
        }

        private void TxtlocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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

        private void TxtlocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (StrAction == "Save")
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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

        private void TxtlocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (StrAction == "Save")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CalenderYear");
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

        //private void Add_Click(object sender, EventArgs e)
        //{

        //}
    }
}
