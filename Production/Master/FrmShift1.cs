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
    public partial class FrmShift1 : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();

       
    
       
        int IncNo;

        public FrmShift1()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }



        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtsLunchTotaltime.Text != "")
                {
                    if (TxtTotTime.Text != "")
                    {
                        if (TxtTotTime.Text.Length == 5)
                        {
                            DateTime DT6 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
                            DateTime DT5 = Convert.ToDateTime(TxtTotTime.Text);
                            TimeSpan TS = DT5 - DT6;
                            TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
                        }
                        else
                        {
                            TxtTotalWorkingTime.Clear();
                        }
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtShiftCode.Text == "")
                {
                    //MessageBox.Show("UOM Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //TxtShiftCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CodeGen();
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                Insert(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                Insert(StrFlagtype);
            }
        }

        public void DisplayHeaderTable(String ShiftCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectShiftMaster(ShiftCode, "Select");
            if (dt.Rows.Count > 0)
            {
                TxtShiftCode.Text = dt.Rows[0]["ShiftCode"].ToString();
                TxtShiftName.Text = dt.Rows[0]["ShiftName"].ToString();
                TxtStartTime.Text = Convert.ToDateTime(dt.Rows[0]["StartTime"]).ToString("HH:mm");
                TxtEndTime.Text = Convert.ToDateTime(dt.Rows[0]["EndTime"]).ToString("HH:mm");
                TxtTotTime.Text = Convert.ToDateTime(dt.Rows[0]["TotalHrs"]).ToString("HH:mm");
                TxtLunchStTime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["LunchStartTime"].ToString()))? Convert.ToDateTime(dt.Rows[0]["LunchStartTime"]).ToString("HH:mm"):"";
                TxtLuchEndTime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["LunchEndTime"].ToString()))? Convert.ToDateTime(dt.Rows[0]["LunchEndTime"]).ToString("HH:mm"):"";
                TxtsLunchTotaltime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["LunchTotalTime"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["LunchTotalTime"]).ToString("HH:mm") : "";
                TxtTotalWorkingTime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["TotalWorkingTime"].ToString()))? Convert.ToDateTime(dt.Rows[0]["TotalWorkingTime"]).ToString("HH:mm"):"";
                ChkNightShift.Checked = Convert.ToBoolean(dt.Rows[0]["NightShift"]);
                TxtShortName.Text = dt.Rows[0]["ShortName"].ToString();
                TxtTotalBreakStime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["PlanCleanTime"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["PlanCleanTime"]).ToString("HH:mm") : "";
                TxtbreakETime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakEndTime"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakEndTime"]).ToString("HH:mm") : "";
                TxtTotalBreaktime.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakTotalTime"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakTotalTime"]).ToString("HH:mm") : "";

                Txtbk1std.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakStartTime"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakStartTime"]).ToString("HH:mm") : "";
                Txtbkstd2.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakStartTime2"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakStartTime2"]).ToString("HH:mm") : "";
                TxtbreakETime2.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakEndTime2"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakEndTime2"]).ToString("HH:mm") : "";
                Txtbkstd3.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakStartTime3"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakStartTime3"]).ToString("HH:mm") : "";
                TxtbreakETime3.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakEndTime3"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakEndTime3"]).ToString("HH:mm") : "";
                TxtbkTotaltme2.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakTotalTime2"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakTotalTime2"]).ToString("HH:mm") : "";
                Txtbktotaltme3.Text = (!String.IsNullOrEmpty(dt.Rows[0]["BreakTotalTime3"].ToString())) ? Convert.ToDateTime(dt.Rows[0]["BreakTotalTime3"]).ToString("HH:mm") : "";
            }
        }



        private void Insert(String Type)
        {
            dt = BL.ShiftMaster(TxtShiftCode.Text, TxtShiftName.Text, TxtStartTime.Text, TxtEndTime.Text, TxtTotTime.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtShiftCode.Text,TxtLunchStTime.Text,TxtLuchEndTime.Text,
                TxtsLunchTotaltime.Text, TxtTotalWorkingTime.Text, Convert.ToInt16(ChkNightShift.Checked), TxtShortName.Text, TxtTotalBreakStime.Text, TxtbreakETime.Text,
                TxtTotalBreaktime.Text, Txtbk1std.Text, Txtbkstd2.Text, TxtbreakETime2.Text, Txtbkstd3.Text, TxtbreakETime3.Text, TxtbkTotaltme2.Text, Txtbktotaltme3.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Shift Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtShiftCode.Focus();
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdShift.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectShiftMaster("", "Fill");
            if (dt.Rows.Count > 0)
            {
                GrdShift.AutoGenerateColumns = false;
                GrdShift.DataSource = dt;
                SW.SWRowHeaderNo(GrdShift);

                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdShift.Rows.Add();
                //    GrdShift.Rows[i].Cells[0].Value = dt.Rows[i]["Shiftcode"].ToString();
                //    GrdShift.Rows[i].Cells[1].Value = dt.Rows[i]["ShiftName"].ToString();

                //}
            }
            else
            {
                GrdShift.DataSource = dt;
                GrdShift.Refresh();
            }
        }

        private void FillGrid1()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectShiftMaster("", "ShowAll");
            if (dt.Rows.Count > 0)
            {
                GrdShift.AutoGenerateColumns = false;
                GrdShift.DataSource = dt;
                SW.SWRowHeaderNo(GrdShift);
 
            }
            else
            {
                GrdShift.DataSource = dt;
                GrdShift.Refresh();
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Shift":
                    SW.SWComSearch("select distinct ShiftCode,ShiftName from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Shift":
                    TxtSShiftCode.Text = FrmView.listvar;
                    break;
            }
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Shift Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtShiftCode.Focus();
                    CodeGen();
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
                TxtSShiftCode.Clear();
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

        private void FrmShift_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtTotTime_TextChanged(object sender, EventArgs e)
        {
            // TxtTotTime.Text = (TxtStartTime.Text + TxtEndTime.Text).ToString();
        }

        private void FrmShift_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdShift);
                SW.SWRowHeaderNo(GrdShift);
                SW.SetFunctionalrights("HR", "Shift Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectShiftMaster("", "ShiftAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtShiftName, DtSelect);
                //*****//
                TxtShiftCode.Focus();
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
        }

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_Shift", "IncNo", "", "", MdlAuto.StrAccYear, "");
            TxtShiftCode.Text = Convert.ToString(String.Format("{0:D3}", IncNo));
        }

        private void FrmShift_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Shift Master");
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

        private void FrmShift_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdShift_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdShift.CurrentRow.Cells[0].Value) != "")
                {
                    FrmShift_Activated("", e);

                    if (GrdShift.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("HR", "Shift Master");
                        StrAction = "Update";

                        DisplayHeaderTable(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "Select");
                        SW.SWFormButtonStatus(this, "Update");
                        TxtShiftName.Focus();
                        //TxtTotalBreaktime.Enabled = true;
                    }

                    else if (GrdShift.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("HR", "Shift Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This ShiftCode", "Tbl_EmployeeMaster", "ShiftCode", Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "", "", "Employee Master"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectShiftMaster(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "Delete");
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
                                FillGrid();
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

        private void GrdShift_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShift);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShift_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShift);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftCode_KeyDown(object sender, KeyEventArgs e)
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


        private void TxtShiftCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShiftCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Shift", "ShiftCode", TxtShiftCode.Text) == false)
                        {
                            TxtShiftCode.Text = "";
                            TxtShiftCode.Focus();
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

        private void TxtShiftName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShiftName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Shift", "ShiftName", TxtShiftName.Text) == false)
                        {
                            TxtShiftName.Text = "";
                            TxtShiftName.Focus();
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

        private void TxtSShiftCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Shift");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shift");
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

        private void TxtSShiftCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSShiftCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shift");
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

        private void TxtSShiftCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shift");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSShiftCode_Leave(object sender, EventArgs e)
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

        private void TxtSShiftCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSShiftCode.Text != "")
                {
                    //GrdShift.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectShiftMaster(FrmView.listvar, "Select");
                    if (dt.Rows.Count > 0)
                    {
                        GrdShift.AutoGenerateColumns = false;
                        GrdShift.DataSource = dt;
                        SW.SWRowHeaderNo(GrdShift);

                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdShift.Rows.Add();
                        //    GrdShift.Rows[i].Cells[0].Value = dt.Rows[i]["ShiftCode"].ToString();
                        //    GrdShift.Rows[i].Cells[1].Value = dt.Rows[i]["ShiftName"].ToString();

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

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtStartTime);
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

        private void TxtEndTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtEndTime);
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

        private void TxtTotTime_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtStartTime.Text != "")
                {
                    if (TxtEndTime.Text != "")
                    {
                        if (TxtEndTime.Text.Length == 5)
                        {
                            DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                            DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                            TimeSpan TS = DT2 - DT1;
                            TxtTotTime.Text = TS.ToString().Substring(0, 5);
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

        private void TxtTotTime_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtsLunchTotaltime.Text != "")
            //    {
            //        if (TxtTotTime.Text != "")
            //        {
            //            if (TxtTotTime.Text.Length == 5)
            //            {
            //                DateTime DT6 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
            //                DateTime DT5 = Convert.ToDateTime(TxtTotTime.Text);
            //                TimeSpan TS = DT5 - DT6;
            //                TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
            //            }
            //            else
            //            {
            //                TxtTotalWorkingTime.Clear();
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
        }

        private void TxtEndTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtStartTime.Text != "")
                {
                    if (TxtEndTime.Text != "")
                    {
                        if (TxtEndTime.Text.Length == 5)
                        {
                            TimeSpan TS;
                            if (ChkNightShift.Checked == false)
                            {
                                DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                                DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                                 TS = DT2 - DT1;
                            }
                            else
                            {
                                DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                                DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                                DT2=DT2.AddDays(1);
                                TS = DT2 - DT1;
                            }
                            TxtTotTime.Text = TS.ToString().Substring(0, 5);
                        }
                        if (ChkNightShift.Checked == false)
                        {
                            if (Convert.ToDateTime(TxtEndTime.Text) < Convert.ToDateTime(TxtStartTime.Text))
                            {
                                MessageBox.Show("End Time Should Not Be Lesthen Start Time", CompanyName);
                                TxtTotTime.Clear();
                                TxtEndTime.Clear();
                                TxtEndTime.Focus();
                            }
                        }
                    }
                }
                else
                {
                    TxtTotTime.Clear();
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

        private void TxtShiftCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLunchStTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtLunchStTime);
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

        private void TxtLuchEndTime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtLuchEndTime);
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

        private void TxtLuchEndTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtLunchStTime.Text != "")
                {
                    if (TxtLuchEndTime.Text != "")
                    {
                        if (TxtLuchEndTime.Text.Length == 5)
                        {
                            if (Convert.ToDateTime(TxtLuchEndTime.Text) < Convert.ToDateTime(TxtLunchStTime.Text))
                            {
                                MessageBox.Show(" Lunch End Time Should Not Be Less then Lunch Start Time", CompanyName);
                                TxtLuchEndTime.Clear();
                                TxtsLunchTotaltime.Clear();
                                TxtTotalWorkingTime.Clear();
                                TxtLuchEndTime.Focus();
                            }
                        }
                        if (TxtLuchEndTime.Text.Length == 5)
                        {

                            DateTime DT3 = Convert.ToDateTime(TxtLunchStTime.Text);
                            DateTime DT4 = Convert.ToDateTime(TxtLuchEndTime.Text);
                            TimeSpan TS = DT4 - DT3;
                            TxtsLunchTotaltime.Text = TS.ToString().Substring(0, 5);
                            if (TxtsLunchTotaltime.Text != "")
                            {
                                if (TxtTotTime.Text != "")
                                {
                                    if (TxtTotTime.Text.Length == 5)
                                    {
                                        DateTime DT6 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
                                        DateTime DT5 = Convert.ToDateTime(TxtTotTime.Text);
                                        TimeSpan TS1 = DT5 - DT6;
                                        TxtTotalWorkingTime.Text = TS1.ToString().Substring(0, 5);
                                    }
                                    else
                                    {
                                        TxtTotalWorkingTime.Clear();
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    TxtsLunchTotaltime.Clear();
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

        private void TxtsLunchTotaltime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtsLunchTotaltime.Text != "")
                {
                    if (TxtTotTime.Text != "")
                    {
                        if (TxtTotTime.Text.Length == 5)
                        {
                            DateTime DT6 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
                            DateTime DT5 = Convert.ToDateTime(TxtTotTime.Text);
                            TimeSpan TS = DT5 - DT6;
                            TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
                        }
                        else
                        {
                            TxtTotalWorkingTime.Clear();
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
            //try
            //{
            //    if (TxtLunchStTime.Text != "")
            //    {
            //        if (TxtLuchEndTime.Text != "")
            //        {
            //            if (TxtLuchEndTime.Text.Length == 5)
            //            {
            //                DateTime DT3 = Convert.ToDateTime(TxtLunchStTime.Text);
            //                DateTime DT4 = Convert.ToDateTime(TxtLuchEndTime.Text);
            //                TimeSpan TS = DT4 - DT3;
            //                TxtsLunchTotaltime.Text = TS.ToString().Substring(0, 5);
            //            }
            //            else
            //            {
            //                TxtsLunchTotaltime.Clear();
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
        }

        private void TxtTotalWorkingTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTotTime.Text != "")
                {
                    if (TxtsLunchTotaltime.Text != "")
                    {
                        if (TxtTotalWorkingTime.Text.Length == 5)
                        {
                            DateTime DT5 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
                            DateTime DT6 = Convert.ToDateTime(TxtTotTime.Text);
                            TimeSpan TS = DT6 - DT5;
                            TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
                        }
                        else
                        {
                            TxtTotalWorkingTime.Clear();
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

        private void TxtLunchStTime_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtsLunchTotaltime_TextChanged(object sender, EventArgs e)
        {
            if (TxtTotTime.Text != "")
            {
                if (TxtsLunchTotaltime.Text != "")
                {

                        DateTime DT5 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
                        DateTime DT6 = Convert.ToDateTime(TxtTotTime.Text);
                        TimeSpan TS = DT6 - DT5;
                        TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
                }
            }
        }

        private void TxtTotalBreakStime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtTotalBreakStime);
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

        private void TxtbreakETime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtbreakETime);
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

        private void TxtbreakETime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Txtbk1std.Text != "")
                {
                    if (TxtbreakETime.Text != "")
                    {
                        if (TxtbreakETime.Text.Length == 5)
                        {
                            if (Convert.ToDateTime(TxtbreakETime.Text) < Convert.ToDateTime(Txtbk1std.Text))
                            {
                                MessageBox.Show(" Break1 End Time Should Not Be Less then Break1 Start Time", CompanyName);
                                TxtbreakETime.Clear();
                                Txtbk1std.Clear();
                                //TxtTotalWorkingTime.Clear();
                                TxtbreakETime.Focus();
                            }
                        }
                        if (TxtbreakETime.Text.Length == 5)
                        {

                            DateTime DT3 = Convert.ToDateTime(Txtbk1std.Text);
                            DateTime DT4 = Convert.ToDateTime(TxtbreakETime.Text);
                            TimeSpan TS = DT4 - DT3;
                            TxtTotalBreaktime.Text = TS.ToString().Substring(0, 5);

                        }
                    }
                }
                else
                {
                    TxtTotalBreaktime.Clear();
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

        private void TxtTotalBreaktime_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtTotalBreaktime);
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

        private void Txtbk1std_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, Txtbk1std);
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

        private void Txtbkstd2_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, Txtbkstd2);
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

        private void TxtbreakETime2_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtbreakETime2);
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

        private void TxtbreakETime2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Txtbkstd2.Text != "")
                {
                    if (TxtbreakETime2.Text != "")
                    {
                        if (TxtbreakETime2.Text.Length == 5)
                        {
                            if (Convert.ToDateTime(TxtbreakETime2.Text) < Convert.ToDateTime(Txtbkstd2.Text))
                            {
                                MessageBox.Show("Break2 End Time Should Not Be Less then Break2 Start Time", CompanyName);
                                TxtbreakETime2.Clear();
                                Txtbkstd2.Clear();
                                //TxtTotalWorkingTime.Clear();
                                TxtbreakETime2.Focus();
                            }
                        }
                        if (TxtbreakETime2.Text.Length == 5)
                        {

                            DateTime DT3 = Convert.ToDateTime(Txtbkstd2.Text);
                            DateTime DT4 = Convert.ToDateTime(TxtbreakETime2.Text);
                            TimeSpan TS = DT4 - DT3;
                            TxtbkTotaltme2.Text = TS.ToString().Substring(0, 5);

                        }
                    }
                }
                else
                {
                    TxtbkTotaltme2.Clear();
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

        private void Txtbkstd3_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, Txtbkstd3);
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

        private void TxtbreakETime3_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, TxtbreakETime3);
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

        private void TxtbreakETime3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Txtbkstd3.Text != "")
                {
                    if (TxtbreakETime3.Text != "")
                    {
                        if (TxtbreakETime3.Text.Length == 5)
                        {
                            if (Convert.ToDateTime(TxtbreakETime3.Text) < Convert.ToDateTime(Txtbkstd3.Text))
                            {
                                MessageBox.Show("Break2 End Time Should Not Be Less then Break2 Start Time", CompanyName);
                                TxtbreakETime3.Clear();
                                Txtbkstd3.Clear();
                                //TxtTotalWorkingTime.Clear();
                                TxtbreakETime3.Focus();
                            }
                        }
                        if (TxtbreakETime3.Text.Length == 5)
                        {

                            DateTime DT3 = Convert.ToDateTime(Txtbkstd3.Text);
                            DateTime DT4 = Convert.ToDateTime(TxtbreakETime3.Text);
                            TimeSpan TS = DT4 - DT3;
                            Txtbktotaltme3.Text = TS.ToString().Substring(0, 5);

                        }
                    }
                }
                else
                {
                    Txtbktotaltme3.Clear();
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
