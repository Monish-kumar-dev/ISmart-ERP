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
    public partial class FrmScheduleDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();

        String StrAction, StrErrorResult;
        public FrmScheduleDetails()
        {
            InitializeComponent();
        }

        private void FrmScheduleDetails_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSchedule);
                SW.SWRowHeaderNo(GrdSchedule);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertScheduleDetails(StrFlagtype);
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
                //if (TxtCostCenterCode.Text == "")
                //{
                //    MessageBox.Show("Cost Center Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtCostCenterCode.Focus();
                //}
                //else
                //{
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();             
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

        private void InsertScheduleDetails(String Type)
        {          
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();           
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("UnderSchedule", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScheduleDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["UnderSchedule"] = Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value);
                DRow["ScheduleDescription"] =  Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.ScheduleDetails(Type,DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                 SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSchedule.Rows.Clear();
            DataTable selectdtData = new DataTable();
            selectdtData = BL.selectScheduleDetails("Select");
            if (selectdtData.Rows.Count > 1)
            {
                for (int i = 0; i < selectdtData.Rows.Count; i++)
                {
                    GrdSchedule.Rows.Add();
                    GrdSchedule.Rows[i].Cells[0].Value = selectdtData.Rows[i]["UnderSchedule"].ToString();
                    GrdSchedule.Rows[i].Cells[1].Value = selectdtData.Rows[i]["ScheduleDescription"].ToString();
                }
            }
            else
            {
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[0].Cells[0].Value = "Schedule I";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[1].Cells[0].Value = "Schedule II";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[2].Cells[0].Value = "Schedule III";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[3].Cells[0].Value = "Schedule IV";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[4].Cells[0].Value = "Schedule V";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[5].Cells[0].Value = "Schedule VI";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[6].Cells[0].Value = "Schedule VII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[7].Cells[0].Value = "Schedule VIII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[8].Cells[0].Value = "Schedule IX";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[9].Cells[0].Value = "Schedule X";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[10].Cells[0].Value = "Schedule XI";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[11].Cells[0].Value = "Schedule XII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[12].Cells[0].Value = "Schedule XIII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[13].Cells[0].Value = "Schedule XIV";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[14].Cells[0].Value = "Schedule XV";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[15].Cells[0].Value = "Schedule XVI";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[16].Cells[0].Value = "Schedule XVII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[17].Cells[0].Value = "Schedule XVIII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[18].Cells[0].Value = "Schedule XIX";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[19].Cells[0].Value = "Schedule XX";

                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[20].Cells[0].Value = "Schedule XXI";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[21].Cells[0].Value = "Schedule XXII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[22].Cells[0].Value = "Schedule XXIII";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[23].Cells[0].Value = "Schedule XXIV";
                GrdSchedule.Rows.Add();
                GrdSchedule.Rows[24].Cells[0].Value = "Schedule XXV";
            }
        }

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void FrmScheduleDetails_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmScheduleDetails_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSchedule, 0, 13);
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSchedule);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSchedule.Rows.Insert(GrdSchedule.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSchedule);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {

               if (GrdSchedule.CurrentCell.ColumnIndex == 1)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        e.KeyChar = Char.ToUpper(e.KeyChar);
                    }
                }

             
            
            
        }

    
    }
}
