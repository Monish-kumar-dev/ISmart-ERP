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
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class CashEntry : Form
    {
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        SWOTCommon SW = new SWOTCommon();
        String StrAction, StrErrorResult, ErrorResult;
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        public CashEntry()
        {
            InitializeComponent();
        }
        protected void SLNo()
        {
            DataTable Dtbank = new DataTable();

            Dtbank = BL.CashEntry("No", Dtbank, TxtSLNO.Text, "", "", "", "", 1, 1);
            if (Dtbank.Rows.Count > 0)
            {
                if (Dtbank.Rows[0][0].ToString() != "")
                {
                    int SlNo = Convert.ToInt32(Dtbank.Rows[0][0].ToString()) + 1;
                    TxtSLNO.Text = SlNo.ToString();
                }
                else
                {
                    TxtSLNO.Text = "1";

                }
            }
            else
            {
                TxtSLNO.Text = "1";

            }
            TxtSLDATE.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "I";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "U";
                    InsertTable(FlagType);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {
            if (FlagType == "I")
            {
                SLNo();
            }

            DataTable DtInsert = new DataTable();
            DataTable InsertDt = new DataTable();
            DataTable DtData = new DataTable();

            DataRow DRow1 = null;
            DtData.Columns.Add(new DataColumn("CashEntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ACC_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("DeptCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Narration", typeof(string)));

            //DRow1["RevNo"] = Convert.ToString(TxtLocationCode.Text + "" + Txtrevno.Text + '/' + TxtAccYear.Text);
            for (int i = 0; i < Grdcashentry.RowCount - 1; i++)
            {
                DRow1 = DtData.NewRow();
                DRow1["CashEntryDate"] = Convert.ToString(Grdcashentry.Rows[i].Cells[0].Value);
                DRow1["ACC_Code"] = Convert.ToString(Grdcashentry.Rows[i].Cells[1].Value);
                DRow1["Amount"] = Convert.ToString(Grdcashentry.Rows[i].Cells[3].Value);
                DRow1["DeptCode"] = Convert.ToString(Grdcashentry.Rows[i].Cells[4].Value);
                DRow1["Description"] = Convert.ToString(Grdcashentry.Rows[i].Cells[6].Value);
                DRow1["Narration"] = Convert.ToString(Grdcashentry.Rows[i].Cells[7].Value);
                //DRow1["SLNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow1);
                InsertDt = DtData;

            }
            dt.Rows.Clear();
            dt = BL.CashEntry(FlagType, InsertDt, TxtSLNO.Text, TxtSLDATE.Text, Drpmonth.Text, Txtyear.Text, "", 1, 1);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Grdcashentry.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                StrAction = "Save";
                Btnsubmit.Text = "&Submit";
                FillGrid();
                SLNo();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            Grdcash.Rows.Clear();
            DataTable dtselect = new DataTable();

            dtselect = BL.CashEntry("S", dtselect, "", "", "", "", "", 1, 1);
            if (dtselect.Rows.Count > 0)
            {
                for (int i = 0; i < dtselect.Rows.Count; i++)
                {
                    Grdcash.Rows.Add();
                    Grdcash.Rows[i].Cells[0].Value = dtselect.Rows[i]["SLNo"].ToString();
                    Grdcash.Rows[i].Cells[1].Value = Convert.ToDateTime(dtselect.Rows[i]["SLDATE"]).ToString("dd/MM/yyyy");
                    Grdcash.Rows[i].Cells[2].Value = dtselect.Rows[i]["CashEntry_Month"].ToString();
                    Grdcash.Rows[i].Cells[3].Value = dtselect.Rows[i]["CashEntry_Year"].ToString();

                }
                SW.SWRowHeaderNo(Grdcash);
            }
        }


        private void CashEntry_Load_1(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(Grdcash);
                SW.SWRowHeaderNo(Grdcash);
                SW.SWGridColor(Grdcashentry);
                SW.SWRowHeaderNo(Grdcashentry);
                SW.SWGridColor(GrdUpload);
                SW.SWRowHeaderNo(GrdUpload);
                Grdcashentry.Rows.Clear();
                StrAction = "Save";
                SLNo();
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

        private void Grdcash_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(Grdcash.CurrentRow.Cells[0].Value) != "")
                {
                    if (Grdcash.CurrentCell.ColumnIndex == 4)
                    {
                        DataTable Dtbank = new DataTable();
                        StrAction = "Update";
                        Btnsubmit.Text = "&Update";
                        DisplayDtTable(Convert.ToString(Grdcash.CurrentRow.Cells["Sno"].Value));
                        Dtbank = BL.CashEntry("SE", Dtbank, TxtSLNO.Text, TxtSLDATE.Text, Drpmonth.Text, "", "", 1, 1);
                        TxtSLNO.Text = Convert.ToString(Grdcash.CurrentRow.Cells[0].Value);
                        TxtSLDATE.Text = Convert.ToDateTime(Grdcash.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        Drpmonth.Text = Convert.ToString(Grdcash.CurrentRow.Cells[2].Value);
                        Txtyear.Text = Convert.ToString(Grdcash.CurrentRow.Cells[3].Value);
                        TblCash.SelectedTab = Add;

                    }
                    else if (Grdcash.CurrentCell.ColumnIndex == 5)
                    {


                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.CashEntry("D", DeleteDtData, Convert.ToString(Grdcash.CurrentRow.Cells[0].Value), "", "", "", "", 1, 1);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                FillGrid();
                                StrAction = "Submit";
                                Btnsubmit.Text = "&Submit";
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);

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

        public void DisplayDtTable(String SLNO)
        {
            try
            {
                Grdcashentry.Rows.Clear();
                DataTable DS = new DataTable();
                DS = BL.CashEntry("S1", DS, SLNO, TxtSLDATE.Text, Drpmonth.Text, Txtyear.Text, "", 1, 1);
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        Grdcashentry.Rows.Add();
                        Grdcashentry.Rows[i].Cells[0].Value = Convert.ToDateTime(DS.Rows[i]["CashEntryDate"]).ToString("dd/MM/yyyy");
                        Grdcashentry.Rows[i].Cells[1].Value = DS.Rows[i]["ACC_Code"].ToString();
                        Grdcashentry.Rows[i].Cells[2].Value = SW.SWGet_Name("Subgroup_name", "Tbl_SubGroupCosting", "Subgroup_code", DS.Rows[i]["ACC_Code"].ToString());
                        Grdcashentry.Rows[i].Cells[3].Value = DS.Rows[i]["Amount"].ToString();
                        Grdcashentry.Rows[i].Cells[4].Value = DS.Rows[i]["DeptCode"].ToString();
                        Grdcashentry.Rows[i].Cells[5].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", DS.Rows[i]["DeptCode"].ToString());
                        Grdcashentry.Rows[i].Cells[6].Value = DS.Rows[i]["Description"].ToString();
                        Grdcashentry.Rows[i].Cells[7].Value = DS.Rows[i]["Narration"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {

                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.CashEntry("S9", selectDtData, Txtsearch.Text, "", "", "", "", 1, 1);
                    Grdcash.Rows.Clear();
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            Grdcash.Rows.Add();
                            Grdcash.Rows[i].Cells[0].Value = selectDtData.Rows[i]["SLNo"].ToString();
                            Grdcash.Rows[i].Cells[1].Value = selectDtData.Rows[i]["SLDATE"].ToString();
                            Grdcash.Rows[i].Cells[2].Value = selectDtData.Rows[i]["CashEntry_Month"].ToString();
                            Grdcash.Rows[i].Cells[3].Value = selectDtData.Rows[i]["CashEntry_Year"].ToString();
                        }
                        SW.SWRowHeaderNo(Grdcash);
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
             try
            {
            switch (_strOpt)
            {
                case "Cash":
                    SW.SWComSearch("select distinct SLNo,SLDate from Tbl_CashEntry", "Cash", "SLNo", "SLDate", this, "", "SLNo", "SL Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "CostHead":
                    SW.SWComSearch("Select Subgroup_code ,Subgroup_name  from  Tbl_SubGroupCosting where 1=1 ", "CostHead", "Subgroup_code", "Subgroup_name", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                    break;

                case "Department":
                    SW.SWComSearch("Select DepartmentCode ,DepartmentName from  Tbl_DepartmentMaster  where 1=1 ", "Department", "DepartmentCode", "DepartmentName", this, "where", "Department Code", "Department Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                    break;
            }
        }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Cash":
                    Txtsearch.Text = FrmView.listvar;

                    break;
                case "CostHead":
                    int RowCount = Grdcashentry.RowCount;
                    if ((Grdcashentry.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = Grdcashentry.RowCount;
                        Grdcashentry.Rows.Add();
                        Grdcashentry.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                        Grdcashentry.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                    }
                    else
                    {
                        Grdcashentry.CurrentRow.Cells[1].Value = FrmView.listvar;
                        Grdcashentry.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                        Grdcashentry.CurrentCell = Grdcashentry.CurrentRow.Cells[3];

                    }
                    break;
                case "Department":
                    int RowCount1 = Grdcashentry.RowCount;
                    if ((Grdcashentry.CurrentCell.RowIndex + 1) == RowCount1)
                    {
                        RowCount1 = Grdcashentry.RowCount;
                        Grdcashentry.Rows.Add();
                        Grdcashentry.Rows[RowCount1 - 1].Cells[4].Value = FrmView.listvar;
                        Grdcashentry.Rows[RowCount1 - 1].Cells[5].Value = FrmView.ListSubVar;
                    }
                    else
                    {
                        Grdcashentry.CurrentRow.Cells[4].Value = FrmView.listvar;
                        Grdcashentry.CurrentRow.Cells[5].Value = FrmView.ListSubVar;
                        // GrdCostHead.CurrentCell = GrdCostHead.Rows.Cells[13];
                    }
                    break;
            }
        }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Cash");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashEntry");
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

        private void Txtsearch_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Txtsearch, label4, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Cash");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashEntry");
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

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Cash");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashEntry");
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

        private void Txtsearch_Leave(object sender, EventArgs e)
        {
            try
            {
                //label8.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (SW.ValidateForm(this))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

                        StrAction = "Save";
                        Btnsubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        Btnsubmit.Enabled = true;
                        SLNo();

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

        private void Btncancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    Grdcashentry.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    Btnsubmit.Text = "&Submit";
                    Btnsubmit.Enabled = true;
                    SLNo();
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

        //private void Grdcashentry_KeyDown(object sender, KeyEventArgs e)
        //{
        //    try
        //    {
        //        if (e.KeyCode == Keys.Enter)
        //        {
        //            e.SuppressKeyPress = true;
        //            if (Convert.ToString(Grdcashentry.CurrentRow.Cells[0].Value) != "")
        //            {
        //                SW.SWGridLastColRowGen(Grdcashentry, 0, 13);
        //            }
        //            else
        //            {
        //                e.SuppressKeyPress = true;
        //            }
        //        }

        //        else if (e.KeyCode == Keys.F3)
        //        {
        //            DataGridViewRow DataGrid = new DataGridViewRow();
        //            Grdcashentry.Rows.Insert(Grdcashentry.CurrentRow.Index, DataGrid);
        //        }
        //        else if (e.KeyCode == Keys.F2)
        //        {
        //            SW.STRowDelete(Grdcashentry);
        //        }
        //        SW.SWRowHeaderNo(Grdcashentry);
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            try
            {
                Txtsearch.Clear();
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

        private void Grdcashentry_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWGridColor(Grdcashentry);
            SW.SWRowHeaderNo(Grdcashentry);
            SW.SWGridColor(Grdcash);
            SW.SWRowHeaderNo(Grdcash);
        }

        private void Grdcashentry_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWGridColor(Grdcashentry);
            SW.SWRowHeaderNo(Grdcashentry);
            SW.SWGridColor(Grdcash);
            SW.SWRowHeaderNo(Grdcash);
        }

        private void TblCash_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCash.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        Btnsubmit.Text = "&Submit";
                        SLNo();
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

        private void BtnDtupload_Click(object sender, EventArgs e)
        {
             if (txtfileuploadDt.Text!="")
            {
                string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                if (Ext == ".xls" || Ext == ".xlsx")
                {

                    String Path = Convert.ToString(txtfileuploadDt.Text);
                    string item = Convert.ToString(CmbUMon.Text + '-' + TxtUYear.Text);
                    FileCopy(Path, item);
                    FillGridFromExcelSheet(Path, Ext, "yes");
                    txtfileuploadDt.Text = Convert.ToString(UplodeFile);
                    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                }
                else
                {
                    MessageBox.Show("Please upload valid Excel File");
                    GrdUpload.DataSource = null;
                }
                }
                else
                {
                    MessageBox.Show("Please upload Excel File");                 
                    GrdUpload.DataSource = null;
                    //GrdUpload.DataBind();
                }
        }

        private void BtnDtBrowse_Click(object sender, EventArgs e)
        {
            try
            {

                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;

                    String filename = DialogResult.ToString();
                    var excelApp = new Excel.Application();
                    excelApp.Visible = true;
                    txtfileuploadDt.Text = file;
                    excelApp.Workbooks.Open(txtfileuploadDt.Text);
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

        private void BtnDtdownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path3 = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\CashEntry.xls";
                string Extension = System.IO.Path.GetExtension(Path3);
                System.IO.File.Copy(Path3, sfd.FileName + Extension);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            DataTable dtUploadDT = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow Dr = null;
            dtUploadDT.Columns.Add(new DataColumn("CashEntryDate", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("AccountHead", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("AMT", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Department", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Description", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Narration", typeof(string)));
      
            for (int i = 0; i < GrdUpload.RowCount - 1; i++)
            {
                Dr = dtUploadDT.NewRow();
                Dr["CashEntryDate"] = Convert.ToString(GrdUpload.Rows[i].Cells[0].Value);
                Dr["AccountHead"] = Convert.ToString(GrdUpload.Rows[i].Cells[1].Value);
                Dr["AMT"] = Convert.ToString(GrdUpload.Rows[i].Cells[2].Value);
                Dr["Department"] = Convert.ToString(GrdUpload.Rows[i].Cells[3].Value);             
                Dr["Description"] = Convert.ToString(GrdUpload.Rows[i].Cells[4].Value);
                Dr["Narration"] = Convert.ToString(GrdUpload.Rows[i].Cells[5].Value);
                
                dtUploadDT.Rows.Add(Dr);
                DtAllocate1 = dtUploadDT;
            }

            if (dtUploadDT.Rows.Count > 0)
            {
                DataTable Dtbank = new DataTable();
              
                Dtbank =BL.CashEntry("UP", DtAllocate1, TxtSLNO.Text,TxtSLDATE.Text, CmbUMon.Text, TxtUYear.Text ,"",1, 1);
                ErrorResult = BL.checkErrorinDatatable(Dtbank);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("" + Dtbank.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    StrAction = "Save";
                    CmbUMon.Enabled = true;
                    CmbUMon.SelectedIndex = -1;
                    dtUploadDT.Rows.Clear();
                    GrdUpload.DataSource = null;
                    SW.SWCntrlsClear(this);
                    GrdUpload.Visible = false;
                    FillGrid();
                    SLNo();
                    Btnsubmit.Enabled = true;
                }
            }
        }


        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {
            GrdUpload.Visible = true;
            GrdUpload.DataSource = null;

            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            connectionString = String.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable dt = new DataTable();
            cmd.Connection = conn;
            //Fetch 1st Sheet Name
            conn.Open();
            DataTable dtSchema;
            dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
            string ExcelSheetName = dtSchema.Rows[0]["TABLE_NAME"].ToString();
            conn.Close();
            //Read all data of fetched Sheet to a Data Table
            conn.Open();
            cmd.CommandText = "SELECT * From [" + ExcelSheetName + "]";
            dataAdapter.SelectCommand = cmd;
            dataAdapter.Fill(dt);
            conn.Close();
            DataView dv = new DataView(dt);
            dv.RowFilter = "AccountHead<>''";
            //Bind Sheet Data to GridView
            //gvImportdata.Caption = Path.GetFileName(FilePath);
            GrdUpload.DataSource = dv;
            // GrdUpload.DataBind();
        }

        private void Grdcashentry_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void Grdcashentry_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void Grdcashentry_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Grdcashentry.CurrentCell.ColumnIndex == 1)
            {
                Callsearch("CostHead");
                FrmView FrmV = new FrmView(this, "CashEntry");
                FrmV.Show(this);
            }
            else if (Grdcashentry.CurrentCell.ColumnIndex == 4)
            {
                Callsearch("Department");
                FrmView FrmV = new FrmView(this, "CashEntry");
                FrmV.Show(this);
            }
        }

        private void Grdcashentry_DoubleClick(object sender, EventArgs e)
        {

        }

        private void Grdcashentry_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Grdcashentry.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostHead");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else if (Grdcashentry.CurrentCell.ColumnIndex == 4)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CashEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void Grdcashentry_KeyDown(object sender, KeyEventArgs e)
        {
            if (Grdcashentry.CurrentCell.ColumnIndex == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CostHead");
                    FrmView FrmV = new FrmView(this, "CashEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (Grdcashentry.CurrentCell.ColumnIndex == 4)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    FrmView FrmV = new FrmView(this, "CashEntry");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void Txtyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(Txtyear, e);
        }
    


    }
}
