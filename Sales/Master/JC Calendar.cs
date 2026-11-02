using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class FrmJcCalendar : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public FrmJcCalendar()
        {
            InitializeComponent();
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
                if (TxtEffDate.Text == "")
                {
                    MessageBox.Show("Customer Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEffDate.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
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

        private void InsertTable(string FlagType)
        {

            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EffectiveDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("JcNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("FromDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ToDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoOfDays", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalDays", typeof(string)));
            DtData.Columns.Add(new DataColumn("SiNo", typeof(int)));

            for (int i = 0; i < GrdJc.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EffectiveDate"] = Convert.ToDateTime(TxtEffDate.Text).ToString("dd/MM/yyyy");
                DRow["AccYear"] = TxtAccYear.Text;
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                DRow["JcNo"] = Convert.ToInt32(GrdJc.Rows[i].Cells[0].Value);
                DRow["FromDate"] = Convert.ToDateTime(GrdJc.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                DRow["ToDate"] = Convert.ToDateTime(GrdJc.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy");
                DRow["NoOfDays"] = Convert.ToString(GrdJc.Rows[i].Cells[3].Value);
                DRow["TotalDays"] = TxtTotDays.Text;
                DRow["SiNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.JcMaster(DtAllocate, FlagType);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "JC Calendar");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdJc.Rows.Clear();
                TxtEffDate.Focus();
                TxtAccYear.Text = SWOT_MFG.MdlAuto.StrAccYear;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Calendar":
                    SW.SWComSearch("select distinct EffectiveDate,AccYear from Tbl_JcCalendar", "Calendar", "EffectiveDate", "AccYear", this, "", "Effective Date", "Account Year", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Calendar":
                    TxtSAccYear.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void JC_Calendar_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdJc);
                SW.SWRowHeaderNo(GrdJc);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SetFunctionalrights("Warehouse", "JC Calendar");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtEffDate.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void JC_Calendar_KeyPress(object sender, KeyPressEventArgs e)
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

        private void JC_Calendar_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Warehouse", "JC Calendar");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Warehouse", "JC Calendar");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdJc.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtEffDate.Focus();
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEffDate.Text = Convert.ToDateTime(dateTimePicker1.Value).ToString("dd/MM/yyyy");

            DateTime Nowdt = Convert.ToDateTime(TxtEffDate.Text);
            int NextYear = 0;
            int PrevYear = 0;

            if (Nowdt.Month > 3)
            {
                NextYear = Convert.ToInt32(Nowdt.Year) + 1;
                TxtAccYear.Text = Nowdt.Year.ToString() + "-" + NextYear;
            }
            else
            {
                PrevYear = Convert.ToInt32(Nowdt.Year);
                TxtAccYear.Text =(Convert.ToInt32(PrevYear)-1) + "-" + Nowdt.Year.ToString();
            }
        }

        private void GrdJc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJc.RowCount != 0)
            {
                for (int y = 0; y < GrdJc.RowCount; y++)
                {
                    GrdJc.Rows[y].Cells[0].Value = "" + Convert.ToString(y + 1) + "";
                }
            }

            if (Convert.ToString(GrdJc.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdJc.CurrentRow.Cells[2].Value) != "")
            {
                DateTime day1 = Convert.ToDateTime(GrdJc.CurrentRow.Cells[1].Value);
                DateTime day2 = Convert.ToDateTime(GrdJc.CurrentRow.Cells[2].Value);
                TimeSpan ts = day2 - day1;


                GrdJc.CurrentRow.Cells[3].Value = (ts.Days) + 1;
            }
            double da1 = 0;

            for (int i = 0; i < GrdJc.Rows.Count; i++)
            {
                double da = Convert.ToDouble(GrdJc.Rows[i].Cells[3].Value);

                da1 = Convert.ToDouble(da1 + da);
                TxtTotDays.Text = Convert.ToString(da1);
            }
            //int diffdays = ts.Days;
        }

        private void GrdJc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJc.RowCount != 0)
            {
                for (int y = 0; y < GrdJc.RowCount; y++)
                {
                    GrdJc.Rows[y].Cells[0].Value = "" + Convert.ToString(y + 1) + "";
                }
            }

            double da1 = 0;
            if (Convert.ToString(GrdJc.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdJc.CurrentRow.Cells[2].Value) != "")
            {
                DateTime day1 = Convert.ToDateTime(GrdJc.CurrentRow.Cells[1].Value);
                DateTime day2 = Convert.ToDateTime(GrdJc.CurrentRow.Cells[2].Value);
                TimeSpan ts = day2 - day1;


                GrdJc.CurrentRow.Cells[3].Value = (ts.Days) + 1;
            }
            //int diffdays = ts.Days;
            for (int i = 0; i < GrdJc.Rows.Count; i++)
            {
                double da = Convert.ToDouble(GrdJc.Rows[i].Cells[3].Value);

                da1 = Convert.ToDouble(da1 + da);
                TxtTotDays.Text = Convert.ToString(da1);
            }
        }

        private void GrdJc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdJc);
        }
        public void DisplayDtTable(String Type, String Year)
        {
            try
            {
                GrdJc.Rows.Clear();
                Year = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                dt = BL.SelectJcMaster(Year,"Select");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdJc.Rows.Add();
                        GrdJc.Rows[i].Cells[0].Value = dt.Rows[i]["JcNo"].ToString();
                        GrdJc.Rows[i].Cells[1].Value =Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                        GrdJc.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                        GrdJc.Rows[i].Cells[3].Value = dt.Rows[i]["NoOfDays"].ToString();
                       
                    }
                    TxtTotDays.Text = dt.Rows[0]["TotalDays"].ToString();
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
            try
            {
                GrdType.Rows.Clear();
                DataTable selectdtData = new DataTable();
                selectdtData = BL.SelectJcMaster("","FillGrid");
                if (selectdtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectdtData.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = Convert.ToDateTime(selectdtData.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                        GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["AccYear"].ToString();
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
        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 2)
                    {
                      //  FrmJcCalendar_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "JC Calendar");
                        StrAction = "Update";
                        TxtEffDate.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[0].Value).ToString("dd/MM/yyyy"); ;
                        TxtAccYear.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                        DisplayDtTable("","Select");
                        tabControl1.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        //FrmJcCalendar_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "JC Calendar");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectJcMaster(Convert.ToString((GrdType.CurrentRow.Cells[1].Value)),"Delete");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJcCalendar_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Jc Calendar", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Jc Calendar", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSAccYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSAccYear.Text != "")
                {
                    DataTable selectdtData = new DataTable();
                    selectdtData = BL.SelectJcMaster(TxtSAccYear.Text, "TextChanged");
                    GrdType.Rows.Clear();
                    if (selectdtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectdtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = Convert.ToDateTime(selectdtData.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                            GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["AccYear"].ToString();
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
                TxtSAccYear.Clear();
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdJc.Rows.Clear();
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

        private void TxtSAccYear_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Calendar");
            SWOT_MFG.FrmView Frmv = new SWOT_MFG.FrmView(this,"JcCalendar");
            Frmv.ShowDialog();
        }

        private void TxtSAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Calendar");
                    SWOT_MFG.FrmView Frmv = new SWOT_MFG.FrmView(this, "JcCalendar");
                    Frmv.ShowDialog();
                }
            }
        }

        private void TxtSAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Calendar");
                SWOT_MFG.FrmView Frmv = new SWOT_MFG.FrmView(this, "JcCalendar");
                Frmv.ShowDialog();
            }
        }

        private void TxtSAccYear_Enter(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtSAccYear_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtTotDays_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotDays_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdJc_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdJc);
        }

        private void GrdJc_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdJc);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdJc.Rows.Insert(GrdJc.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdJc);
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEffDate_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_Validated(object sender, EventArgs e)
        {
            if (SW.ChkRepeatData("Tbl_JcCalendar","AccYear",TxtAccYear.Text)==false)
            {
                MessageBox.Show("This Account Year Has Already Been Completed", SW.strCompanyName);
                TxtAccYear.Text = "";
                TxtEffDate.Focus();
            }
        }
    }
}
