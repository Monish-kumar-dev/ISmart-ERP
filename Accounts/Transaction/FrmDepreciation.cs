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
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;

namespace SWOT_MFG
{
    public partial class FrmDepreciation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int MonthInNo = 0;
        int _intIncNo;
        string FlagG = "GJ";
        //string FlagG = "DP";
        DataTable dt = new DataTable();

        public FrmDepreciation()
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

        private void FrmDepreciation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDepreciation);
                SW.SWRowHeaderNo(GrdDepreciation);
                SW.SWGridColor(GrdSDepreciation);
                SW.SWRowHeaderNo(GrdSDepreciation);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                BtnProcess.Focus();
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
                if (CmbMonth.Text != "" && txtYear.Text.Length == 4)
                {
                    String a = txtYear.Text.Substring(0, 4);
                    GrdDepreciation.Columns[2].HeaderText = "Opening W.D.V As On " + txtFrom.Text + "";
                    GrdDepreciation.Columns[9].HeaderText = "Closing W.D.V As On " + txtTo.Text + "";

                    GrdDepreciation.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SeelctDpre(CmbMonth.Text, Convert.ToInt16(txtYear.Text));

                    StrErrorResult = BL.checkErrorinDatatable(dt);

                    if (StrErrorResult == "No Error")
                    {
                        for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        {
                            GrdDepreciation.Rows.Add();
                            GrdDepreciation.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["AccountCode"].ToString();
                            GrdDepreciation.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["AccountName"].ToString();
                            GrdDepreciation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["OpeningValue"].ToString();
                            GrdDepreciation.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Before30SEP"].ToString();
                            GrdDepreciation.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["After30SEP"].ToString();
                            GrdDepreciation.Rows[i].Cells[5].Value = "0.00";
                            GrdDepreciation.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Total"].ToString();
                            GrdDepreciation.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["Percentage"].ToString();
                            GrdDepreciation.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["TotalDep"].ToString();
                            GrdDepreciation.Rows[i].Cells[9].Value = "0.00";
                            GrdDepreciation.Rows[i].Cells[10].Value = SelectDtData.Rows[i]["ClosingOpening"].ToString();
                            GrdDepreciation.Rows[i].Cells[11].Value = SelectDtData.Rows[i]["ClosingBefore"].ToString();
                            GrdDepreciation.Rows[i].Cells[12].Value = SelectDtData.Rows[i]["ClosingAfter"].ToString();
                        }
                    }
                    GrdCalculation();

                    for (int i = 0; i < GrdDepreciation.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdDepreciation.Rows[i].Cells[1].Value) == "")
                        {
                            GrdDepreciation.Rows[i].Cells[2].Value = "";
                            GrdDepreciation.Rows[i].Cells[3].Value = "";
                            GrdDepreciation.Rows[i].Cells[4].Value = "";
                            GrdDepreciation.Rows[i].Cells[5].Value = "";
                            GrdDepreciation.Rows[i].Cells[6].Value = "";
                            GrdDepreciation.Rows[i].Cells[7].Value = "";
                            GrdDepreciation.Rows[i].Cells[8].Value = "";
                            GrdDepreciation.Rows[i].Cells[9].Value = "";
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
                DateTime ToDate = DateTime.Now;
                dt = BL.SelectDepreciation("", "", "BtnSubmit");
                //string qry = "select MAX(ToDt) from Tbl_Depreciation";
                if (dt.Rows.Count>0)
                {
                    if (dt.Rows[0][0].ToString() != "")
                    {
                        ToDate = Convert.ToDateTime(dt.Rows[0][0].ToString());
                    }
                    else
                    {
                        ToDate = Convert.ToDateTime("1999/01/01");
                    }
                }

                if (StrAction == "Update")
                {
                    if (ToDate.ToString("dd/MM/yyyy") != "01/01/1999")
                    {
                        if (Convert.ToDateTime(txtTo.Text) < ToDate)
                        {
                            MessageBox.Show("Next Month Depreciation Moved", CompanyName);
                            return;
                        }
                    }
                }
              
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdDepreciation))
                    {
                        if (Convert.ToString(GrdDepreciation.Rows[0].Cells[0].Value) != "")
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Particulars should not be empty", CompanyName);
                            GrdDepreciation.Focus();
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
                    SW.SWCntrlsClear(this);
                    GrdDepreciation.Rows.Clear();
                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CmbMonth.Enabled = true;
                    txtYear.Enabled = true;
                    FillGrid();
                    //TxtAccountYear.Text = MdlAuto.StrAccYear;
                    CodeGen();
                    BtnProcess.Focus();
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

        private void FrmDepreciation_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmDepreciation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmDepreciation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String FlagType)
        {
            try
            {
                dt.Rows.Clear();
                if (FlagType == "Insert")
                {
                    CodeGen();
                }
                string com = txtCodeGen.Text + TxtVocherNo.Text;
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("OpeningWDV", typeof(String)));
                DtData.Columns.Add(new DataColumn("AdditionBefore30Sep", typeof(String)));
                DtData.Columns.Add(new DataColumn("AdditionAfter30Sep", typeof(String)));
                DtData.Columns.Add(new DataColumn("Deletion", typeof(String)));
                DtData.Columns.Add(new DataColumn("Total", typeof(String)));
                DtData.Columns.Add(new DataColumn("RatePercentage", typeof(String)));
                DtData.Columns.Add(new DataColumn("DepreciationForTheYear", typeof(String)));
                DtData.Columns.Add(new DataColumn("ClosingWDV", typeof(String)));
                DtData.Columns.Add(new DataColumn("ClosingOpenBal", typeof(String)));
                DtData.Columns.Add(new DataColumn("ClosingBefore30SEPBal", typeof(String)));
                DtData.Columns.Add(new DataColumn("ClosingAfter30SEPBal", typeof(String)));
                DtData.Columns.Add(new DataColumn("MonthInNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdDepreciation.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["AccountCode"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value);
                        DRow["OpeningWDV"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[2].Value);
                        DRow["AdditionBefore30Sep"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[3].Value);
                        DRow["AdditionAfter30Sep"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[4].Value);
                        DRow["Deletion"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[5].Value);
                        DRow["Total"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[6].Value);
                        DRow["RatePercentage"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[7].Value);
                        DRow["DepreciationForTheYear"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[8].Value);
                        DRow["ClosingWDV"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[9].Value);
                        DRow["ClosingOpenBal"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[10].Value);
                        DRow["ClosingBefore30SEPBal"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[11].Value);
                        DRow["ClosingAfter30SEPBal"] = Convert.ToString(GrdDepreciation.Rows[i].Cells[12].Value);
                        DRow["MonthInNo"] = Convert.ToString(MonthInNo);
                        DRow["SlNo"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                dt = BL.Depreciation(txtYear.Text, CmbMonth.Text, txtFrom.Text, txtTo.Text, FlagType, SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, com.ToString(), txtAccYear.Text,
                     TxtVocherNo.Text.Substring(0, 5), Convert.ToDateTime(TxtVocherDate.Text).ToString("dd/MM/yyyy"),
                     txtCodeGen.Text, FlagG);


                FlagG = "DP";
                dt = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");

                string strDebitAccCode = "";
                for (int i = 0; i < GrdDepreciation.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value) != "")
                    {
                        if (Convert.ToDouble(GrdDepreciation.Rows[i].Cells[8].Value) > 0)
                        {
                            strDebitAccCode = "";
                            strDebitAccCode = SW.SWGet_NameTwo("AccName", "Tbl_Account", "AccCode", Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value), "Acchead", "DEPRECIATION");

                            dt = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, "", Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value), (Convert.ToDouble(GrdDepreciation.Rows[i].Cells[8].Value).ToString()), "", "", "Depreciation for " + CmbMonth.Text + txtYear.Text, "DP", "", txtAccYear.Text, "", TxtVocherDate.Text, "0", "", "", "0", FlagType, "0");
                        }
                    }
                }

                dt = BL.GACTransaction(com.ToString(), TxtVocherDate.Text, "A00312", "", (Convert.ToDouble(TxtTotalDepForTheYear.Text).ToString()), "", "", "Depreciation for " + CmbMonth.Text + txtYear.Text, "DP", "", txtAccYear.Text, "", TxtVocherDate.Text, "0", "", "", "0", FlagType, "0");


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ReportDocument cryRpt;
                        SW.Readinifile();
                        String reportPath = String.Format("{0}\\Reports\\Depreciation.rpt", Path.GetDirectoryName(Application.ExecutablePath));
                        cryRpt = new ReportDocument();
                        cryRpt.Load(reportPath);
                        cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";

                        String strFormula = ("({Tbl_Depreciation.VoucherNo} = '") + com.ToString() + "')";

                        ConnectionInfo connectionInfo = new ConnectionInfo();
                        connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                        connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                        connectionInfo.UserID = SW.ini_USERID.Trim();
                        connectionInfo.Password = SW.ini_PASSWORD.Trim();
                        SetDBLogonForReport(connectionInfo, cryRpt);
                        cryRpt.Refresh();
                        cryRpt.RecordSelectionFormula = strFormula;
                        cryRpt.PrintToPrinter(1, true, 0, 0);
                        cryRpt.Close();
                    }
                    SW.SWCntrlsClear(this);
                    GrdDepreciation.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CmbMonth.Enabled = true;
                    txtYear.Enabled = true;
                    FillGrid();
                    CodeGen();
                    BtnProcess.Focus();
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

        public void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            try
            {
                Tables tables = reportDocument.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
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
                GrdSDepreciation.Rows.Clear();
                dt = BL.SelectDepreciation("", "", "FillGrid");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSDepreciation.Rows.Add();
                        GrdSDepreciation.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdSDepreciation.Rows[i].Cells[1].Value = dt.Rows[i]["VoucherDate"].ToString();
                        GrdSDepreciation.Rows[i].Cells[2].Value = dt.Rows[i]["Month"].ToString();
                        GrdSDepreciation.Rows[i].Cells[3].Value = dt.Rows[i]["AccountYear"].ToString();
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

        private void TblCtrlDepreciation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlDepreciation.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdDepreciation.Rows.Clear();
                        CodeGen();
                        CmbMonth.Enabled = true;
                        txtYear.Enabled = true;
                    }
                    else
                    {
                        CmbMonth.Enabled = false;
                        txtYear.Enabled = false;
                    }
                    BtnSubmit.Text = "&Submit";
                }
                if (TblCtrlDepreciation.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdDepreciation.Rows.Clear();
                        CodeGen();
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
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

        private void GrdSDepreciation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSDepreciation.CurrentCell.ColumnIndex == 4)
                    {
                        FrmDepreciation_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtVocherNo.Text = Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value).ToString().Substring(6);
                        txtCodeGen.Text = SW.SWGet_Name("Codegen", "Tbl_Depreciation", "VoucherNo", Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value));

                        //TxtVocherNo.Text = Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value).Substring(0,5);
                        //txtAccYear.Text = Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value).Substring(6,9);
                        TxtVocherDate.Text = Convert.ToDateTime(GrdSDepreciation.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        CmbMonth.Text = Convert.ToString(GrdSDepreciation.CurrentRow.Cells[2].Value);
                        txtYear.Text = Convert.ToString(GrdSDepreciation.CurrentRow.Cells[3].Value);
                        GrdDepreciation.Rows.Clear();
                        dt = BL.SelectDepreciation(Convert.ToString(GrdSDepreciation.CurrentRow.Cells[2].Value),Convert.ToString(GrdSDepreciation.CurrentRow.Cells[3].Value),"Select");
                        if (dt.Rows.Count>0)
                        {
                            GrdDepreciation.Rows.Clear();
                           for(int i=0;i<dt.Rows.Count;i++)
                            {
                                GrdDepreciation.Rows.Add();

                                txtAccYear.Text = dt.Rows[i]["Accyear"].ToString();
                                GrdDepreciation.Rows[i].Cells[0].Value = dt.Rows[i]["AccountCode"].ToString();
                                GrdDepreciation.Rows[i].Cells[1].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[i]["AccountCode"].ToString());
                                GrdDepreciation.Rows[i].Cells[2].Value = dt.Rows[i]["OpeningWDV"].ToString();
                                GrdDepreciation.Rows[i].Cells[3].Value = dt.Rows[i]["AdditionBefore30Sep"].ToString();
                                GrdDepreciation.Rows[i].Cells[4].Value = dt.Rows[i]["AdditionAfter30Sep"].ToString();
                                GrdDepreciation.Rows[i].Cells[5].Value = dt.Rows[i]["Deletion"].ToString();
                                GrdDepreciation.Rows[i].Cells[6].Value = dt.Rows[i]["Total"].ToString();
                                GrdDepreciation.Rows[i].Cells[7].Value = dt.Rows[i]["RatePercentage"].ToString();
                                GrdDepreciation.Rows[i].Cells[8].Value = dt.Rows[i]["DepreciationForTheYear"].ToString();
                                GrdDepreciation.Rows[i].Cells[9].Value = dt.Rows[i]["ClosingWDV"].ToString();
                                GrdDepreciation.Rows[i].Cells[10].Value = dt.Rows[i]["ClosingOpenBal"].ToString();
                                GrdDepreciation.Rows[i].Cells[11].Value = dt.Rows[i]["ClosingBefore30SEPBal"].ToString();
                                GrdDepreciation.Rows[i].Cells[12].Value = dt.Rows[i]["ClosingAfter30SEPBal"].ToString();
                                MonthInNo = Convert.ToInt16(dt.Rows[i]["MonthInNo"].ToString());
                                txtFrom.Text = Convert.ToDateTime(dt.Rows[i]["FromDt"].ToString()).ToString("dd/MM/yyyy");
                                txtTo.Text = Convert.ToDateTime(dt.Rows[i]["ToDt"].ToString()).ToString("dd/MM/yyyy");
                            }
                            GrdDepreciation.Columns[2].HeaderText = "Opening W.D.V As On " + txtFrom.Text;
                            GrdDepreciation.Columns[9].HeaderText = "Closing W.D.V As On " + txtTo.Text;
                        }
                        if (dt.Rows.Count>0)
                        {
                            GrdCalculation();

                            int RowCount = GrdDepreciation.RowCount;
                            if (Convert.ToString(GrdDepreciation.Rows[RowCount - 2].Cells[1].Value) != "TOTAL")
                            {
                                GrdDepreciation.Rows.Add();
                                GrdDepreciation.Rows.Add();
                                RowCount = GrdDepreciation.RowCount;
                            }
                            GrdDepreciation.Rows[RowCount - 2].Cells[1].Value = "TOTAL";
                            GrdDepreciation.Rows[RowCount - 2].Cells[2].Value = TxtTotalOpeningWDV.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[3].Value = TxtAddionBefore30SEP.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[4].Value = TxtAddionAfter30SEP.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[5].Value = TxtDeletion.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[6].Value = TxtTotTotal.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[7].Value = TxtPercentage.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[8].Value = TxtTotalDepForTheYear.Text;
                            GrdDepreciation.Rows[RowCount - 2].Cells[9].Value = TxtClosingWDV.Text;
                            GrdDepreciation.Rows[RowCount - 2].DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);


                            for (int i = 0; i < GrdDepreciation.RowCount - 1; i++)
                            {
                                if (Convert.ToString(GrdDepreciation.Rows[i].Cells[1].Value) == "")
                                {
                                    GrdDepreciation.Rows[i].Cells[2].Value = "";
                                    GrdDepreciation.Rows[i].Cells[3].Value = "";
                                    GrdDepreciation.Rows[i].Cells[4].Value = "";
                                    GrdDepreciation.Rows[i].Cells[5].Value = "";
                                    GrdDepreciation.Rows[i].Cells[6].Value = "";
                                    GrdDepreciation.Rows[i].Cells[7].Value = "";
                                    GrdDepreciation.Rows[i].Cells[8].Value = "";
                                    GrdDepreciation.Rows[i].Cells[9].Value = "";
                                }
                            }
                        }
                        TblCtrlDepreciation.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSDepreciation.CurrentCell.ColumnIndex == 5)
                    {
                        FrmDepreciation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        DateTime ToDate = DateTime.Now;
                        dt = BL.SelectDepreciation("", "", "BtnSubmit");
                        if (dt.Rows.Count>0)
                        {
                            ToDate = Convert.ToDateTime(dt.Rows[0][0].ToString());
                        }
                        txtTo.Text = SW.SWGetTblFld("ToDt", "Tbl_Depreciation", "Month", Convert.ToString(GrdSDepreciation.CurrentRow.Cells[2].Value), "AccountYear", Convert.ToString(GrdSDepreciation.CurrentRow.Cells[3].Value), "", "");
                        if (Convert.ToDateTime(txtTo.Text) < ToDate)
                        {
                            MessageBox.Show("Next Month Depreciation Moved", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDepreciation(Convert.ToString(GrdSDepreciation.CurrentRow.Cells[2].Value), Convert.ToString(GrdSDepreciation.CurrentRow.Cells[3].Value), "Delete");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSDepreciation.CurrentRow.Cells[0].Value), "DP", "Delete");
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

        private void GrdDepreciation_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDepreciation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDepreciation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDepreciation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDepreciation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSDepreciation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSDepreciation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSDepreciation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSDepreciation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCalculation()
        {
            try
            {
                Double TotalOpening = 0.00, TotalAddtionBefor30SEP = 0.00, TotalAddtionAfter30SEP = 0.00, TotalDeletion = 0.00,
                    TotTotal = 0.00, TotDEPPerYear = 0.00, TotClossWDV = 0.00, TotalPercetage = 0.00;
                for (int i = 0; i < GrdDepreciation.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdDepreciation.Rows[i].Cells[0].Value) != "")
                    {
                        Double Total = 0.00, RatePercetage = 0.00, DEPPerYear = 0.00, ClossWDV = 0.00,
                        Opening = 0.00, AddtionBefor30SEP = 0.00, AddtionAfter30SEP = 0.00, Deletion = 0.00;
                        Opening = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[2].Value);
                        AddtionBefor30SEP = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[3].Value);
                        AddtionAfter30SEP = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[4].Value);
                        Deletion = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[5].Value);
                        Total = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[6].Value);
                        DEPPerYear = Convert.ToDouble(GrdDepreciation.Rows[i].Cells[8].Value);
                        ClossWDV = Total - DEPPerYear;
                        GrdDepreciation.Rows[i].Cells[9].Value = ClossWDV;
                        TotalOpening = TotalOpening + Opening;
                        TotalAddtionBefor30SEP = TotalAddtionBefor30SEP + AddtionBefor30SEP;
                        TotalAddtionAfter30SEP = TotalAddtionAfter30SEP + AddtionAfter30SEP;
                        TotalDeletion = TotalDeletion + Deletion;
                        TotTotal = TotTotal + Total;
                        TotDEPPerYear = TotDEPPerYear + DEPPerYear;
                        TotClossWDV = TotClossWDV + ClossWDV;
                        TotalPercetage = TotalPercetage + RatePercetage;
                    }
                }
                TxtTotalOpeningWDV.Text = TotalOpening.ToString();
                TxtAddionBefore30SEP.Text = TotalAddtionBefor30SEP.ToString();
                TxtAddionAfter30SEP.Text = TotalAddtionAfter30SEP.ToString();
                TxtDeletion.Text = TotalDeletion.ToString();
                TxtTotTotal.Text = TotTotal.ToString();
                TxtTotalDepForTheYear.Text = TotDEPPerYear.ToString();
                TxtClosingWDV.Text = TotClossWDV.ToString();
                TxtPercentage.Text = TotalPercetage.ToString();
                int RowCount = GrdDepreciation.RowCount;
                if (RowCount > 2)
                {
                    if (Convert.ToString(GrdDepreciation.Rows[RowCount - 2].Cells[1].Value) != "TOTAL")
                    {
                        GrdDepreciation.Rows.Add();
                        GrdDepreciation.Rows.Add();
                        RowCount = GrdDepreciation.RowCount;
                    }
                    GrdDepreciation.Rows[RowCount - 2].Cells[1].Value = "TOTAL";
                    GrdDepreciation.Rows[RowCount - 2].Cells[2].Value = TxtTotalOpeningWDV.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[3].Value = TxtAddionBefore30SEP.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[4].Value = TxtAddionAfter30SEP.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[5].Value = TxtDeletion.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[6].Value = TxtTotTotal.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[7].Value = TxtPercentage.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[8].Value = TxtTotalDepForTheYear.Text;
                    GrdDepreciation.Rows[RowCount - 2].Cells[9].Value = TxtClosingWDV.Text;
                    GrdDepreciation.Rows[RowCount - 2].DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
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

        private void GrdDepreciation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDepreciation.CurrentRow.Cells[0].Value) == "")
                {
                    GrdDepreciation.CurrentRow.Cells[7].ReadOnly = true;
                }
                else
                {
                    GrdDepreciation.CurrentRow.Cells[7].ReadOnly = false;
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

        private void GrdDepreciation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDepreciation, 1, 13);
                } 
                if (e.KeyCode == Keys.F2)
                {
                }
                SW.SWRowHeaderNo(GrdDepreciation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if ((CmbMonth.Text != "" && txtYear.Text.Length == 4) && (BtnSubmit.Text != "&Update"))
                {
                    String varType = "";
                    dt = BL.SelectDepreciation(txtYear.Text + "/" + CmbMonth.Text + "/01", "", "TxtChanged");
                   // qry = "select DATEADD(M,1,'" + txtYear.Text + "/" + CmbMonth.Text + "/01')-1";
                    if (dt.Rows.Count>0)
                    {
                        varType = dt.Rows[0][0].ToString();
                    }
                    TxtVocherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    codegenew();
                    if (Convert.ToDateTime(varType) > SW.SWDateNow())
                    {
                        MessageBox.Show("You can process on end of the month", SW.strCompanyName);
                        CmbMonth.SelectedIndex = -1;
                        txtYear.Clear();
                    }
                }
                if ((CmbMonth.Text != "" && txtYear.Text.Length == 4) && (BtnSubmit.Text == "&Submit"))
                {
                    string NextMonth = "";
                    String varType = "";
                    int NextYear = 0;

                    txtFrom.Text = Convert.ToDateTime(txtYear.Text + "/" + CmbMonth.Text + "/01").ToString("dd/MM/yyyy");
                    dt = BL.SelectDepreciation("", "", "TxtChanged1");
                   // qry = "Select Distinct DateName(M,EndDate+1),Case When DateName(M,EndDate+1)='January' Then AccountYear+1 Else AccountYear End from (Select MAX(ToDt) EndDate from Tbl_Depreciation)A,Tbl_Depreciation B Where A.EndDate=B.ToDt";
                    if (dt.Rows.Count>0)
                    {
                        NextMonth = dt.Rows[0][0].ToString();
                        NextYear = Convert.ToInt16(dt.Rows[0][1].ToString());
                    }

                    if (NextMonth != "")
                    {
                        if (CmbMonth.Text != NextMonth.ToUpper().Substring(0,3) || txtYear.Text != NextYear.ToString())
                        {
                            MessageBox.Show("The next depreciation is " + NextMonth + "-" + NextYear.ToString());
                            txtYear.Clear();
                            CmbMonth.SelectedIndex = -1;
                            return;
                        }
                    }
                    txtFrom.Text = Convert.ToDateTime(txtYear.Text + "/" + CmbMonth.Text + "/01").ToString("dd/MM/yyyy");
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectDepreciation(txtFrom.Text, txtFrom.Text, "Txtchanged2");
                   // qry = "select DATEADD(M,1,'" + Convert.ToDateTime(txtFrom.Text).ToString("yyyy/MM/dd") + "')-1,Month('" + Convert.ToDateTime(txtFrom.Text).ToString("yyyy/MM/dd") + "')";
                    if (dt1.Rows.Count>0)
                    {
                        varType = dt1.Rows[0][0].ToString();
                        MonthInNo = Convert.ToInt16(dt1.Rows[0][1].ToString());
                    }
                    //txtTo.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    TxtVocherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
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

        private void CodeGen()
        {
            try
            {
                FlagG = "GJ";
                txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                _intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void codegenew()
        {
            try
            {
                FlagG = "GJ";
                txtCodeGen.Text = Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMMdd");
                _intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVocherDate.Text).ToString("yyMM"));
                TxtVocherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if ((CmbMonth.Text != "" && txtYear.Text.Length == 4) && (BtnSubmit.Text != "&Update"))
                {
                    String varType = "";

                    dt = BL.SelectDepreciation(txtYear.Text + "/" + CmbMonth.Text + "/01", "", "TxtChanged");
                    if (dt.Rows.Count>0)
                    {
                        varType = dt.Rows[0][0].ToString();
                    }

                    TxtVocherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    codegenew();
                    if (Convert.ToDateTime(varType) > SW.SWDateNow())
                    {
                        MessageBox.Show("You can process on end of the month", SW.strCompanyName);
                        CmbMonth.SelectedIndex = -1;
                        txtYear.Clear();
                    }
                }
                if ((CmbMonth.Text != "" && txtYear.Text.Length == 4) && (BtnSubmit.Text == "&Submit"))
                {
                    string NextMonth = "";
                    String varType = "";
                    int NextYear=0;


                    txtFrom.Text = Convert.ToDateTime(txtYear.Text + "/" + CmbMonth.Text + "/01").ToString("dd/MM/yyyy");
                    dt = BL.SelectDepreciation("", "", "TxtChanged1");
                    if (dt.Rows.Count>0)
                    {
                        NextMonth = dt.Rows[0][0].ToString();
                        NextYear = Convert.ToInt16(dt.Rows[0][1].ToString());
                    }

                    if(NextMonth!="")
                    {
                        if (CmbMonth.Text != NextMonth.ToUpper().Substring(0, 3) || txtYear.Text != NextYear.ToString())
                        {
                            MessageBox.Show("The next depreciation is " + NextMonth + "-" + NextYear.ToString());
                            txtYear.Clear();
                            CmbMonth.SelectedIndex = -1;
                            return;
                        }
                    }

                    txtFrom.Text = Convert.ToDateTime(txtYear.Text + "/" + CmbMonth.Text + "/01").ToString("dd/MM/yyyy");
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectDepreciation(txtFrom.Text, txtFrom.Text, "Txtchanged2");
                    if (dt1.Rows.Count>0)
                    {
                        varType = dt1.Rows[0][0].ToString();
                        MonthInNo = Convert.ToInt16(dt.Rows[0][1].ToString());
                    }
                    txtTo.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    TxtVocherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");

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

        private void TxtAccountYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtYear.Text != "")
                {
                    if (txtYear.Text.Length != 4)
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        txtYear.Clear();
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
    }
}
