using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Data.OleDb;

namespace SWOT_MFG
{
    public partial class FrmBataUpdations : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        String StrAction, StrErrorResult;
        public FrmBataUpdations()
        {
            InitializeComponent();
        }

        private void FromBataUpdations_Load(object sender, EventArgs e)
        {
            try
            {
                TxtYear.Text = DateTime.Now.ToString("yyyy");
                SW.SWFormColor(this);


                SW.SWGridColor(GrdBata);
                SW.SWRowHeaderNo(GrdBata);

                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                Digit();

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
                InsertBataDetails(StrFlagtype);
            }

            if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertBataDetails(StrFlagtype);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    CmbMon.Enabled = true;
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        Calculation();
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdBata.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    Digit();
                    TxtYear.Text = DateTime.Now.ToString("yyyy");
                    CmbMon.SelectedIndex = -1;
                    CmbMon.Text = "";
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

        private void InsertBataDetails(String Type)
        {
            try
            {
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;


                DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
                DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
                
                DtData.Columns.Add(new DataColumn("D26", typeof(String)));
                DtData.Columns.Add(new DataColumn("D27", typeof(String)));
                DtData.Columns.Add(new DataColumn("D28", typeof(String)));
                DtData.Columns.Add(new DataColumn("D29", typeof(String)));
                DtData.Columns.Add(new DataColumn("D30", typeof(String)));
                DtData.Columns.Add(new DataColumn("D31", typeof(String)));
                DtData.Columns.Add(new DataColumn("D01", typeof(String)));
                DtData.Columns.Add(new DataColumn("D02", typeof(String)));
                DtData.Columns.Add(new DataColumn("D03", typeof(String)));
                DtData.Columns.Add(new DataColumn("D04", typeof(String)));
                DtData.Columns.Add(new DataColumn("D05", typeof(String)));
                DtData.Columns.Add(new DataColumn("D06", typeof(String)));
                DtData.Columns.Add(new DataColumn("D07", typeof(String)));
                DtData.Columns.Add(new DataColumn("D08", typeof(String)));
                DtData.Columns.Add(new DataColumn("D09", typeof(String)));
                DtData.Columns.Add(new DataColumn("D10", typeof(String)));
                DtData.Columns.Add(new DataColumn("D11", typeof(String)));
                DtData.Columns.Add(new DataColumn("D12", typeof(String)));
                DtData.Columns.Add(new DataColumn("D13", typeof(String)));
                DtData.Columns.Add(new DataColumn("D14", typeof(String)));
                DtData.Columns.Add(new DataColumn("D15", typeof(String)));
                DtData.Columns.Add(new DataColumn("D16", typeof(String)));
                DtData.Columns.Add(new DataColumn("D17", typeof(String)));
                DtData.Columns.Add(new DataColumn("D18", typeof(String)));
                DtData.Columns.Add(new DataColumn("D19", typeof(String)));
                DtData.Columns.Add(new DataColumn("D20", typeof(String)));
                DtData.Columns.Add(new DataColumn("D21", typeof(String)));
                DtData.Columns.Add(new DataColumn("D22", typeof(String)));
                DtData.Columns.Add(new DataColumn("D23", typeof(String)));
                DtData.Columns.Add(new DataColumn("D24", typeof(String)));
                DtData.Columns.Add(new DataColumn("D25", typeof(String)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
                DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("TotalAmount", typeof(String)));
                DtData.Columns.Add(new DataColumn("PresentDays", typeof(String)));
                DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("Total",typeof(String))); 


                String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");


                for (int i = 0; i < GrdBata.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["PMonth"] = Convert.ToString(CmbMon.Text);
                    DRow["PYear"] = Convert.ToString(TxtYear.Text);
                    DRow["EmployeeCode"] = Convert.ToString(GrdBata.Rows[i].Cells[0].Value);
                    DRow["EmployeeName"] = Convert.ToString(GrdBata.Rows[i].Cells[1].Value);
                    DRow["PresentDays"] = Convert.ToString(GrdBata.Rows[i].Cells[2].Value);

                    String D26 = "0", D27 = "0", D28 = "0", D29 = "0", D30 = "0", D31 = "0", D01 = "0", D02 = "0", D03 = "0", D04 = "0", D05 = "0";
                    String D06 = "0", D07 = "0", D08 = "0", D09 = "0", D10 = "0", D11 = "0", D12 = "0", D13 = "0", D14 = "0", D15 = "0", D16 = "0";
                    String D17 = "0", D18 = "0", D19 = "0", D20 = "0", D21 = "0", D22 = "0", D23 = "0", D24 = "0", D25 = "0";

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[3].Value) == true)
                    {
                        D26 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[4].Value) == true)
                    {
                        D27 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[5].Value) == true)
                    {
                        D28 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[6].Value) == true)
                    {
                        D29 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[7].Value) == true)
                    {
                        D30 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[8].Value) == true)
                    {
                        D31 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[9].Value) == true)
                    {
                        D01 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[10].Value) == true)
                    {
                        D02 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[11].Value) == true)
                    {
                        D03 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[12].Value) == true)
                    {
                        D04 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[13].Value) == true)
                    {
                        D05 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[14].Value) == true)
                    {
                        D06 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[15].Value) == true)
                    {
                        D07 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[16].Value) == true)
                    {
                        D08 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[17].Value) == true)
                    {
                        D09 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[18].Value) == true)
                    {
                        D10 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[19].Value) == true)
                    {
                        D11 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[20].Value) == true)
                    {
                        D12 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[21].Value) == true)
                    {
                        D13 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[22].Value) == true)
                    {
                        D14 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[23].Value) == true)
                    {
                        D15 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[24].Value) == true)
                    {
                        D16 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[25].Value) == true)
                    {
                        D17 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[26].Value) == true)
                    {
                        D18 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[27].Value) == true)
                    {
                        D19 = "1";
                    }

                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[28].Value) == true)
                    {
                        D20 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[29].Value) == true)
                    {
                        D21 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[30].Value) == true)
                    {
                        D22 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[31].Value) == true)
                    {
                        D23 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[32].Value) == true)
                    {
                        D24 = "1";
                    }
                    if (Convert.ToBoolean(GrdBata.Rows[i].Cells[33].Value) == true)
                    {
                        D25 = "1";
                    }


                    DRow["D26"] = Convert.ToString(D26);
                    DRow["D27"] = Convert.ToString(D27);
                    DRow["D28"] = Convert.ToString(D28);
                    DRow["D29"] = Convert.ToString(D29);
                    DRow["D30"] = Convert.ToString(D30);
                    DRow["D31"] = Convert.ToString(D31);
                    DRow["D01"] = Convert.ToString(D01);
                    DRow["D02"] = Convert.ToString(D02);
                    DRow["D03"] = Convert.ToString(D03);
                    DRow["D04"] = Convert.ToString(D04);
                    DRow["D05"] = Convert.ToString(D05);
                    DRow["D06"] = Convert.ToString(D06);
                    DRow["D07"] = Convert.ToString(D07);
                    DRow["D08"] = Convert.ToString(D08);
                    DRow["D09"] = Convert.ToString(D09);
                    DRow["D10"] = Convert.ToString(D10);
                    DRow["D11"] = Convert.ToString(D11);
                    DRow["D12"] = Convert.ToString(D12);
                    DRow["D13"] = Convert.ToString(D13);
                    DRow["D14"] = Convert.ToString(D14);
                    DRow["D15"] = Convert.ToString(D15);
                    DRow["D16"] = Convert.ToString(D16);
                    DRow["D17"] = Convert.ToString(D17);
                    DRow["D18"] = Convert.ToString(D18);
                    DRow["D19"] = Convert.ToString(D19);
                    DRow["D20"] = Convert.ToString(D20);
                    DRow["D21"] = Convert.ToString(D21);
                    DRow["D22"] = Convert.ToString(D22);
                    DRow["D23"] = Convert.ToString(D23);
                    DRow["D24"] = Convert.ToString(D24);
                    DRow["D25"] = Convert.ToString(D25);


                    DRow["TotalAmount"] = Convert.ToString(GrdBata.Rows[i].Cells[34].Value);
                    DRow["Remarks"] = Convert.ToString(GrdBata.Rows[i].Cells[35].Value);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = EntryDate;
                    DRow["MonthNo"] = Convert.ToInt16(CmbMon.SelectedIndex) + 1;
                    DRow["Total"] = TxtTotal.Text;

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                dt = BL.BataUpdation(CmbMon.Text, TxtYear.Text, TxtFrom.Text, TxtTo.Text, Type, txtActBata.Text, TxtosBata1.Text, DtAllocate);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    //MessageBox.Show("Saved Successfully", SW.strCompanyName);
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdBata.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    Digit();
                    TxtYear.Text = DateTime.Now.ToString("yyyy");

                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                selectdtData = BL.SelectBataUpdation("", "", "", "", "FillGrid","","");
                if (selectdtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectdtData.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = selectdtData.Rows[i]["PMonth"].ToString();
                        GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["PYear"].ToString();
                        GrdType.Rows[i].Cells[2].Value = Convert.ToDateTime(selectdtData.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                        GrdType.Rows[i].Cells[3].Value = Convert.ToDateTime(selectdtData.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                        GrdType.Rows[i].Cells[4].Value = selectdtData.Rows[i]["Total"].ToString();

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

        private void GrdBata_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBata);
        }

        private void GrdBata_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBata);
        }

        private void FromBataUpdations_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FromBataUpdations_KeyPress(object sender, KeyPressEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "BataUpdation":
                        SW.SWComSearch("select distinct PMonth,PYear,FromDate,ToDate  from Tbl_BataUpdations", "BataUpdation", "PMonth", "PYear", this, "", "Month", " Year", "Asc", "FromDate", "From Date", "ToDate", "To Date", "", "", "", "", "", "", "", 0, "");
                        break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {


                    case "BataUpdation":
                        TxtSMonth.Text = FrmView.listvar;
                        TxtSYear.Text = FrmView.ListSubVar;
                        TxtFrom.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                        TxtTo.Text = Convert.ToDateTime(FrmView.ListSubVar2).ToString("dd/MM/yyyy");
                        break;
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

        private void GrdBata_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBata, 0, 13);
                }

                if (e.KeyCode == Keys.F1)
                {
                    if (GrdBata.CurrentCell.ColumnIndex == 0)
                    {

                    }


                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdBata);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBata.Rows.Insert(GrdBata.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdBata);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBata_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdBata.CurrentCell.ColumnIndex == 1)
                    {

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

        private void GrdBata_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBata.CurrentCell.ColumnIndex == 1)
                {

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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbMon.Text != "" && TxtYear.Text != "")
                {
                    if (TxtYear.Text != "")
                    {
                        if (TxtYear.Text.Length == 4)
                        {
                            if (StrAction == "Save")
                            {
                                if (SW.ChkRepeatDataTwo("Tbl_BataUpdations", "PMonth", CmbMon.Text, "PYear", TxtYear.Text) == false)
                                {
                                    MessageBox.Show("Already  process done for this month", CompanyName);
                                    CmbMon.SelectedIndex = -1;
                                    CmbMon.Focus();
                                    return;
                                }

                                int monno1 = Convert.ToInt16(CmbMon.SelectedIndex);
                                if (Convert.ToInt16(CmbMon.SelectedIndex) < 10)
                                {
                                    //TxtFrom.Text = "26" + "/" + "0" + monno1 + "/" + DateTime.Now.ToString("yyyy");
                                    if (monno1 == 0)
                                    {
                                        TxtFrom.Text = "26" + "/" + "12/" +Convert.ToString(Convert.ToDouble(TxtYear.Text)-1);
                                    }
                                    else
                                    {
                                        TxtFrom.Text = "26" + "/" + "0" + monno1 + "/" + DateTime.Now.ToString("yyyy");
                                    }
                                }
                                else
                                {
                                    TxtFrom.Text = "26" + "/" + monno1 + "/" + DateTime.Now.ToString("yyyy");
                                }
                                int monno = Convert.ToInt16(CmbMon.SelectedIndex) + 1;
                                if (monno == 13)
                                {
                                    TxtTo.Text = "25" + "/" + "01" + "/" + DateTime.Now.AddYears(1).ToString("yyyy");
                                }

                                else if (Convert.ToInt16(monno) < 10)
                                {
                                    TxtTo.Text = "25" + "/" + "0" + monno + "/" + DateTime.Now.ToString("yyyy");
                                }
                                else
                                {
                                    TxtTo.Text = "25" + "/" + monno + "/" + DateTime.Now.ToString("yyyy");
                                }
                                
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Valid Year", CompanyName);
                            TxtYear.Clear();
                            TxtYear.Focus();
                        }
                    }

                    dt = BL.SelectBataUpdation("", "", "", "", "SelectEmployee", TxtFrom.Text, TxtTo.Text);
                    GrdBata.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdBata.Rows.Add();
                            GrdBata.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdBata.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                            GrdBata.Rows[i].Cells[2].Value = dt.Rows[i]["PresentDays"].ToString();
                            txtActBata.Text = dt.Rows[i]["Amount"].ToString();

                        }
                        Calculation();
                    }
                }
                else
                {
                    MessageBox.Show("Pls Select Month & Year", SW.strCompanyName);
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

        private void GrdBata_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Calculation();
        }


        private void Calculation()
        {
            try
            {
                int count;
                double TotalAmount = 0;
                for (int i = 0; i < GrdBata.Rows.Count; i++)
                {
                    count = 0;
                    for (int j = 3; j < 34; j++)
                    {
                        if (Convert.ToBoolean(GrdBata.Rows[i].Cells[j].Value) == true)
                        {
                            count = count + 1;
                        }
                    }
                    if (TxtosBata1.Text == "") TxtosBata1.Text = "0.0";
                    if (txtActBata.Text == "") txtActBata.Text = "0.0";
                    TotalAmount = (Convert.ToDouble(GrdBata.Rows[i].Cells[2].Value) - Convert.ToDouble(count)) * Convert.ToDouble(txtActBata.Text);
                    GrdBata.Rows[i].Cells[34].Value = Convert.ToDouble(TotalAmount) + (Convert.ToDouble(TxtosBata1.Text) * Convert.ToDouble(count));
                    Double Total =0.00;
                    for (int j = 0; j < GrdBata.Rows.Count - 1; j++)
                    {
                        Total = Total + Convert.ToDouble(GrdBata.Rows[j].Cells[34].Value);
                        TxtTotal.Text = Convert.ToDouble(Total).ToString();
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

        public void DisplayDtTable(String Type, String Mon, String Year)
        {
            try
            {
                Mon = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                Year = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                dt = BL.SelectBataUpdation("", "", Mon, Year, "SelectDt","","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdBata.Rows.Add();
                        GrdBata.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdBata.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                        GrdBata.Rows[i].Cells[2].Value = dt.Rows[i]["PresentDays"].ToString();
                        txtActBata.Text = dt.Rows[i]["ActBata"].ToString();
                        TxtosBata1.Text = dt.Rows[i]["OSBata"].ToString();

                        if (Convert.ToString(dt.Rows[i]["D26"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[3].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D27"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[4].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D28"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[5].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D29"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[6].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D30"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[7].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D31"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[8].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D01"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[9].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D02"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[10].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D03"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[11].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D04"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[12].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D05"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[13].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D06"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[14].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D07"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[15].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D08"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[16].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D09"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[17].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D10"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[18].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D11"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[19].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D12"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[20].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D13"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[21].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D14"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[22].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D15"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[23].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D16"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[24].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D17"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[25].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D18"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[26].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D19"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[27].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D20"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[28].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D21"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[29].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D22"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[30].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D23"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[31].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D24"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[32].Value = true;
                        }
                        if (Convert.ToString(dt.Rows[i]["D25"]) == "1")
                        {
                            GrdBata.Rows[i].Cells[33].Value = true;
                        }
                        GrdBata.Rows[i].Cells[34].Value = dt.Rows[i]["TotalAmount"].ToString();
                        GrdBata.Rows[i].Cells[35].Value = dt.Rows[i]["Remarks"].ToString();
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
                    if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        FromBataUpdations_Activated("", e);
                        StrAction = "Update";
                        CmbMon.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        TxtYear.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                        TxtFrom.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[2].Value).ToString("dd/MM/yyyy");
                        TxtTo.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[3].Value).ToString("dd/MM/yyyy");
                        TxtTotal.Text = Convert.ToString(GrdType.CurrentRow.Cells[4].Value);


                        DisplayDtTable("SelectDt", "", "");


                        tabCtrlMobDeduc.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        CmbMon.Enabled = true;
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                        FromBataUpdations_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectBataUpdation("", "", Convert.ToString((GrdType.CurrentRow.Cells[0].Value)), Convert.ToString((GrdType.CurrentRow.Cells[1].Value)), "Delete","","");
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

        private void tabCtrlMobDeduc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabCtrlMobDeduc.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdBata.Rows.Clear();
                    Digit();
                    CmbMon.SelectedIndex = -1;
                    CmbMon.Enabled = true;
                    CmbMon.Text = "";
                    TxtYear.Text = DateTime.Now.ToString("yyyy");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdBata.Rows.Clear();
                        FillGrid();
                        Digit();
                        CmbMon.SelectedIndex = -1;
                        CmbMon.Enabled = true;
                        TxtYear.Text = DateTime.Now.ToString("yyyy");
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

        public void Digit()
        {

        }

        private void FromBataUpdations_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Bata Updations", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Bata Updations", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSMonth_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BataUpdation");
                FrmView frmv = new FrmView(this, "BataUpdation");
                frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMonth_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    Callsearch("BataUpdation");
                    FrmView frmv = new FrmView(this, "BataUpdation");
                    frmv.ShowDialog();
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

        private void TxtSMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BataUpdation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BataUpdation");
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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);

        }

        private void TxtSMonth_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMonth.Text != "" && TxtSYear.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataTable selectdtData = new DataTable();
                    selectdtData = BL.SelectBataUpdation("", "", TxtSMonth.Text, TxtYear.Text, "SelectedIndexChanged2","","");
                    if (selectdtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectdtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = selectdtData.Rows[i]["PMonth"].ToString();
                            GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["PYear"].ToString();
                            GrdType.Rows[i].Cells[2].Value = Convert.ToDateTime(selectdtData.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                            GrdType.Rows[i].Cells[3].Value = Convert.ToDateTime(selectdtData.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                            GrdType.Rows[i].Cells[4].Value = selectdtData.Rows[i]["Total"].ToString();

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



        private void TxtSYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                CmbMon.SelectedIndex = -1;
                TxtSYear.Clear();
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {
                        if (StrAction == "Save")
                        {
                            if (SW.ChkRepeatDataTwo("Tbl_BataUpdations", "PMonth", CmbMon.Text, "PYear", TxtYear.Text) == false)
                            {
                                MessageBox.Show("Already  process done for this month", CompanyName);
                                CmbMon.SelectedIndex = -1;
                                CmbMon.Focus();
                                return;
                            }


                            int monno1 = Convert.ToInt16(CmbMon.SelectedIndex);
                           

                            
                            if (Convert.ToInt16(CmbMon.SelectedIndex) < 10)
                            {
                                 if (monno1 == 0)
                                    {
                                        TxtFrom.Text = "26" + "/" + "12/" +Convert.ToString(Convert.ToDouble(TxtYear.Text)-1);
                                    }
                                    else
                                    {
                                        TxtFrom.Text = "26" + "/" + "0" + monno1 + "/" + DateTime.Now.ToString("yyyy");
                                    }
                            }
                            else
                            {
                                TxtFrom.Text = "26" + "/" + monno1 + "/" + DateTime.Now.ToString("yyyy");

                            }

                            int monno = Convert.ToInt16(CmbMon.SelectedIndex) + 1;
                            if (monno == 13)
                            {
                                TxtTo.Text = "25" + "/" + "01" + "/" + DateTime.Now.AddYears(1).ToString("yyyy");
                            }

                            else if (Convert.ToInt16(monno) < 10)
                            {
                                TxtTo.Text = "25" + "/" + "0" + monno + "/" + DateTime.Now.ToString("yyyy");
                            }
                            else
                            {
                                TxtTo.Text = "25" + "/" + monno + "/" + DateTime.Now.ToString("yyyy");
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtYear.Clear();
                        TxtYear.Focus();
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

        private void TxtSYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSYear.Text != "")
                {
                    if (TxtSYear.Text.Length == 4)
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        String StrSql = "";
                        dt = BL.SelectBataUpdation("", "", TxtSMonth.Text, TxtSYear.Text, "Validated2","","");
                        SqlCommand cmd = new SqlCommand(StrSql, con);
                        GrdType.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdType.Rows.Add();
                                GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["PMonth"].ToString();
                                GrdType.Rows[i].Cells[1].Value = dt.Rows[i]["PYear"].ToString();
                                GrdType.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                                GrdType.Rows[i].Cells[3].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"]).ToString("dd/MM/yyyy");
                                GrdType.Rows[i].Cells[4].Value = dt.Rows[i]["Total"].ToString();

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

        private void txtActBata_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(txtActBata.Text, e);
        }

        private void TxtosBata1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtosBata1.Text, e);
        }

        private void GrdBata_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //int count;

                //for (int i = 0; i < GrdBata.Rows.Count; i++)
                //{
                //    count = 0;
                //    for (int j = 3; j < 34; j++)
                //    {
                //        if (Convert.ToBoolean(GrdBata.Rows[i].Cells[j].Value) == true)
                //        {

                //            count = count + 1;
                //        }
                //    }

                //    if (TxtosBata1.Text == "")
                //    {
                //        TxtosBata1.Text = "0.0";
                //    }

                //    GrdBata.Rows[i].Cells[34].Value = Convert.ToDouble(TxtosBata1.Text) * Convert.ToDouble(count);
                //}
                Calculation();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void GrdBata_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int count;

                for (int i = 0; i < GrdBata.Rows.Count; i++)
                {
                    count = 0;
                    for (int j = 3; j < 34; j++)
                    {
                        if (Convert.ToBoolean(GrdBata.Rows[i].Cells[j].Value) == true)
                        {

                            count = count + 1;
                        }
                    }

                    if (TxtosBata1.Text == "")
                    {
                        TxtosBata1.Text = "0.0";
                    }

                    GrdBata.Rows[i].Cells[34].Value = Convert.ToDouble(TxtosBata1.Text) * Convert.ToDouble(count);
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

        private void TxtosBata1_Validated(object sender, EventArgs e)
        {
            Calculation();
        }

        private void GrdBata_Validated(object sender, EventArgs e)
        {
            Calculation();
        }

       
    }
}