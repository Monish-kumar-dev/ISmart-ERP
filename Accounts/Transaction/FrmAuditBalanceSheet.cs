using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

using System.Threading;

namespace SWOT_MFG
{
    public partial class FrmAuditBalanceSheet : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IncNo;
        Double temp, temp1, temp2;
        Double Total;
        String AccCode, AccName, AccYr, SchCategory, accmode;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        double Balance;
        double OpenBalance;
        //SqlDataReader TheReader;

        //private bool isProcessRunning = false;

        public FrmAuditBalanceSheet()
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
            IncNo = SW.SWGetMaxCode("Tbl_AuditBalanceSheetHt", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountingYear.Text = MdlAuto.StrAccYear;
            if (TxtFromDate.Text == "")
            {
                TxtFromDate.Text = "01/04/" + MdlAuto.StrAccYear.Substring(0, 4);
                TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }

        private void FrmAuditBalanceSheet_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWFormColor(this);
                //SW.SWGridColor(GrdAuditBalanceSheet);
                //SW.SWRowHeaderNo(GrdAuditBalanceSheet);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtAccYearN.Text = MdlAuto.StrAccYear.ToString();
                TxtFromDate.Focus();

                GrdTrial.Rows.Count = 4;
                GrdTrial.Rows.Fixed = 4;
                GrdTrial.Cols.Count = 5;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                GrdTrial.AllowFreezing = AllowFreezingEnum.Both;
                //foreach (Column c in GrdTrial.Cols)
                //{
                //    c.AllowMerging = true;
                //}

                ////GrdTrial.AllowMerging = AllowMergingEnum.Free;
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial.Cols[i].AllowMerging = true;
                for (int i = 0; i < GrdTrial.Rows.Fixed; i++)
                    GrdTrial.Rows[i].AllowMerging = true;

                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[1, i] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtToDate.Text).ToString("dd / MMM / yyyy");
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[2, i] = "Profit & Loss Statement";



                GrdTrial[3, 0] = "Sl No";
                GrdTrial[3, 1] = "Particulars";
                GrdTrial[3, 2] = "Schedule";
                GrdTrial[3, 3] = "Amount At the End of Current Year";
                GrdTrial[3, 4] = "Amount at the End of Previous Year";


                GrdTrial.Rows[0].AllowMerging = true;
                GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[1].AllowMerging = true;
                GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[2].AllowMerging = true;
                GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[3].AllowMerging = true;
                GrdTrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                ////GrdTrial.AllowSorting = AllowSortingEnum.None;
                //////GrdTrial.AllowMerging = AllowMergingEnum.Nodes;
                //////c1FlexGrid1.SelectionMode = SelectionModeEnum.Cell;
                GrdTrial.ExtendLastCol = true;
                //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
                GrdTrial.Tree.Style = TreeStyleFlags.Simple;
                GrdTrial.Tree.Column = 0;


                GrdTrial.AutoSizeCols();
                GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                GrdTrial.Cols[0].Width = 100;
                GrdTrial.Cols[1].Width = 500;
                GrdTrial.Cols[2].Width = 200;
                GrdTrial.Cols[3].Width = 200;
                GrdTrial.Cols[4].Width = 200;
                TxtEntryNo.Focus();


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAuditBalanceSheet_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmAuditBalanceSheet_FormClosing(object sender, FormClosingEventArgs e)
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

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, LblDate, 0);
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

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDate);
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

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                        TxtFromDate.Focus();
                    }
                    else
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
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
                TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Focus();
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

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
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

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtToDate);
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

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtToDate.Text != "")
                {
                    if (TxtToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDate.Text);
                        TxtToDate.Clear();
                        TxtToDate.Focus();
                    }
                    else
                    {
                        if (TxtFromDate.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                            {
                                TxtToDate.Text = "";
                                TxtToDate.Focus();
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
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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
                InsertAudit(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertAudit(StrFlagtype);
            }
        }

        private void InsertAudit(String Type)
        {
            if (Type == "Insert")
            {
                CodeGen();
            }
            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataTable Data1 = new DataTable();
            DataTable DataAllocate1 = new DataTable();
            DataTable DataAllocate2 = new DataTable();
            DataRow Datarow = null;
            Data.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            Data.Columns.Add(new DataColumn("Sno", typeof(string)));
            Data.Columns.Add(new DataColumn("Particulars", typeof(string)));
            Data.Columns.Add(new DataColumn("Schedule", typeof(string)));
            Data.Columns.Add(new DataColumn("CurrentPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("PreviousPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("TitleHead", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

            Data1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            Data1.Columns.Add(new DataColumn("Sno", typeof(string)));
            Data1.Columns.Add(new DataColumn("Particulars", typeof(string)));
            Data1.Columns.Add(new DataColumn("Schedule", typeof(string)));
            Data1.Columns.Add(new DataColumn("CurrentPeriodAmount", typeof(string)));
            Data1.Columns.Add(new DataColumn("PreviousPeriodAmount", typeof(string)));
            Data1.Columns.Add(new DataColumn("TitleHead", typeof(string)));
            Data1.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdAuditBalanceSheet.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccountingYear.Text;
                Datarow["Sno"] = GrdAuditBalanceSheet.Rows[i].Cells[0].Value;
                Datarow["Particulars"] = GrdAuditBalanceSheet.Rows[i].Cells[1].Value;
                Datarow["Schedule"] = GrdAuditBalanceSheet.Rows[i].Cells[2].Value;
                Datarow["CurrentPeriodAmount"] = GrdAuditBalanceSheet.Rows[i].Cells[3].Value;
                Datarow["PreviousPeriodAmount"] = GrdAuditBalanceSheet.Rows[i].Cells[4].Value;
                Datarow["TitleHead"] = GrdAuditBalanceSheet.Rows[i].Cells[5].Value;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate = Data;
            }

            for (int i = 0; i < GrdProfit.Rows.Count - 1; i++)
            {
                Datarow = Data1.NewRow();
                Datarow["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccountingYear.Text;
                Datarow["Sno"] = GrdProfit.Rows[i].Cells[0].Value;
                Datarow["Particulars"] = GrdProfit.Rows[i].Cells[1].Value;
                Datarow["Schedule"] = GrdProfit.Rows[i].Cells[2].Value;
                Datarow["CurrentPeriodAmount"] = GrdProfit.Rows[i].Cells[3].Value;
                Datarow["PreviousPeriodAmount"] = GrdProfit.Rows[i].Cells[4].Value;
                Datarow["TitleHead"] = GrdProfit.Rows[i].Cells[5].Value;
                Datarow["SlNo"] = i + 1;
                Data1.Rows.Add(Datarow);
                DataAllocate1 = Data1;
            }

            dt = BL.InsertAudit(TxtEntryNo.Text + '/' + TxtAccountingYear.Text, TxtEntryDate.Text, TxtAccountingYear.Text, IncNo.ToString(),
                TxtFromDate.Text, TxtToDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Type, DataAllocate,DataAllocate1,DataAllocate2);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
              
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                //AutoDepartmentCode();
                TxtEntryNo.Focus();

                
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
                string sql;
                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceSheetHt where substring(entryno,6,9)='"+ TxtAccountingYear.Text +"'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                
                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceSheetDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                
                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceProfitDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                CodeGen();
                //if (BtnSubmit.Text == "&Submit")
                //{
                    StrAction = "Save";
                //}
                //else
                //{
                //    StrAction = "Update";
                //}
                if (TxtEntryNo.Text == "")
                {
                    MessageBox.Show("Entry No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdAuditBalanceSheet))
                        {
                            //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //{
                                ChangeRecord(StrAction);
                            //}
                        }
                        String strFormula = "";

                    

                        strFormula = "";

                        FrmRptView frmrep1 = new FrmRptView("Reports//profit.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
                        frmrep1.Show();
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

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           
            if (TxtFromDate.Text != "")
            {
                if (TxtToDate.Text != "")
                {
                    DataTable SelectDtData = new DataTable();
                    

                    progressBar1.Value = 0;
                    progressBar1.Visible = true;
                    progressBar1.Style = ProgressBarStyle.Blocks;
                    progressBar1.Maximum = 300;
                    progressBar1.Step = 1;
                   

                    for (int i=0; i < 100; i++)
                    {
                        progressBar1.PerformStep();
                    }


                    GrdTrial.Rows.Count = 4;
                    GrdTrial.Rows.Fixed = 4;
                    GrdTrial.Cols.Count = 7;
                   
                    GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                    GrdTrial.AllowFreezing = AllowFreezingEnum.Both;
                    
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial.Cols[i].AllowMerging = true;
                    for (int i = 0; i < GrdTrial.Rows.Fixed; i++)
                        GrdTrial.Rows[i].AllowMerging = true;

                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[1, i] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtToDate.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[2, i] = "Profit & Loss Statement";



                    GrdTrial[3, 0] = "Sl No";
                    GrdTrial[3, 1] = "Particulars";
                    GrdTrial[3, 2] = "Schedule";
                    GrdTrial[3, 3] = "Amount At the End of Current Year";
                    GrdTrial[3, 4] = "Amount at the End of Previous Year";
                    GrdTrial[3, 5] = "Head";
                    GrdTrial[3, 6] = "Credit/Debit";


                    GrdTrial.Rows[0].AllowMerging = true;
                    GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[1].AllowMerging = true;
                    GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[2].AllowMerging = true;
                    GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[3].AllowMerging = true;
                    GrdTrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

              
                    GrdTrial.ExtendLastCol = true;
  
                    GrdTrial.Tree.Style = TreeStyleFlags.Simple;
                    GrdTrial.Tree.Column = 0;

                    DataSet SelectDataAudit1 = new DataSet();
                    SelectDataAudit1 = BL.GetPandL(TxtFromDate.Text,TxtToDate.Text,txtAccYearN.Text);
                    if (SelectDataAudit1.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < SelectDataAudit1.Tables[0].Rows.Count; i++)
                        {

                            GrdTrial.Rows.Add();

                            GrdTrial[GrdTrial.Rows.Count - 1, 0] = SelectDataAudit1.Tables[0].Rows[i][0].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 1] = SelectDataAudit1.Tables[0].Rows[i][1].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 2] = SelectDataAudit1.Tables[0].Rows[i][2].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 3] = SW.CurrencyFormat(Convert.ToDouble(SelectDataAudit1.Tables[0].Rows[i][3].ToString()), false, 2, "");
                            GrdTrial[GrdTrial.Rows.Count - 1, 4] = SelectDataAudit1.Tables[0].Rows[i][4].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 5] = SelectDataAudit1.Tables[0].Rows[i][6].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 6] = SelectDataAudit1.Tables[0].Rows[i]["ClosingType"].ToString();


                            if (SelectDataAudit1.Tables[0].Rows[i][6].ToString() == "MainHead")
                            {
                                CellRange rg = GrdTrial.GetCellRange(GrdTrial.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Green;
                            }
                            if (SelectDataAudit1.Tables[0].Rows[i][6].ToString() == "SubHead")
                            {
                                CellRange rg = GrdTrial.GetCellRange(GrdTrial.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Blue;
                            }
                            if (SelectDataAudit1.Tables[0].Rows[i][6].ToString() == "TotalHead")
                            {
                                CellRange rg = GrdTrial.GetCellRange(GrdTrial.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Red;

                            }
                           
                            progressBar1.PerformStep();
                        }
                    }

                    GrdTrial.AutoSizeCols();
                    GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                    GrdTrial.Cols[0].Width = 100;
                    GrdTrial.Cols[1].Width = 500;
                    GrdTrial.Cols[2].Width = 200;
                    GrdTrial.Cols[3].Width = 200;
                    GrdTrial.Cols[4].Width = 200;
                    GrdTrial.Cols[5].Visible = false;
                    GrdTrial.Cols[6].Width = 200;
                    GrdTrial.Cols[4].Visible = false;



                    GridBalance.Rows.Count = 4;
                    GridBalance.Rows.Fixed = 4;
                    GridBalance.Cols.Count = 7;
                
                    GridBalance.AllowMerging = AllowMergingEnum.RestrictCols;
                    GridBalance.AllowDragging = AllowDraggingEnum.Both;
                    GridBalance.AllowFreezing = AllowFreezingEnum.Both;
                   
                    for (int i = 0; i < GridBalance.Cols.Count; i++)
                        GridBalance.Cols[i].AllowMerging = true;
                    for (int i = 0; i < GridBalance.Rows.Fixed; i++)
                        GridBalance.Rows[i].AllowMerging = true;

                    for (int i = 0; i < GridBalance.Cols.Count; i++)
                        GridBalance[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
                    for (int i = 0; i < GridBalance.Cols.Count; i++)
                        GridBalance[1, i] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtToDate.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GridBalance.Cols.Count; i++)
                        GridBalance[2, i] = "Balance Sheet";



                    GridBalance[3, 0] = "Sl No";
                    GridBalance[3, 1] = "Particulars";
                    GridBalance[3, 2] = "Schedule";
                    GridBalance[3, 3] = "Amount At the End of Current Year";
                    GridBalance[3, 4] = "Amount at the End of Previous Year";
                    GridBalance[3, 5] = "Head";
                    GridBalance[3, 6] = "Credit/Debit";


                    GridBalance.Rows[0].AllowMerging = true;
                    GridBalance.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GridBalance.Rows[1].AllowMerging = true;
                    GridBalance.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GridBalance.Rows[2].AllowMerging = true;
                    GridBalance.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GridBalance.Rows[3].AllowMerging = true;
                    GridBalance.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GridBalance.ExtendLastCol = true;
           
                    GridBalance.Tree.Style = TreeStyleFlags.Simple;
                    GridBalance.Tree.Column = 0;

                    if (SelectDataAudit1.Tables[1].Rows.Count > 0)
                    {
                        for (int i = 0; i < SelectDataAudit1.Tables[1].Rows.Count; i++)
                        {

                            GridBalance.Rows.Add();

                            GridBalance[GridBalance.Rows.Count - 1, 0] = SelectDataAudit1.Tables[1].Rows[i][0].ToString();
                            GridBalance[GridBalance.Rows.Count - 1, 1] = SelectDataAudit1.Tables[1].Rows[i][1].ToString();
                            GridBalance[GridBalance.Rows.Count - 1, 2] = SelectDataAudit1.Tables[1].Rows[i][2].ToString();
                            GridBalance[GridBalance.Rows.Count - 1, 3] = SW.CurrencyFormat(Convert.ToDouble(SelectDataAudit1.Tables[1].Rows[i][3].ToString()), false, 2, "");
                            GridBalance[GridBalance.Rows.Count - 1, 4] = SelectDataAudit1.Tables[1].Rows[i][4].ToString();
                            GridBalance[GridBalance.Rows.Count - 1, 5] = SelectDataAudit1.Tables[1].Rows[i][6].ToString();
                            GridBalance[GridBalance.Rows.Count - 1, 6] = SelectDataAudit1.Tables[1].Rows[i]["ClosingType"].ToString();



                            if (SelectDataAudit1.Tables[1].Rows[i][6].ToString() == "MainHead")
                            {
                                CellRange rg = GridBalance.GetCellRange(GridBalance.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Green;
                            }
                            if (SelectDataAudit1.Tables[1].Rows[i][6].ToString() == "SubHead")
                            {
                                CellRange rg = GridBalance.GetCellRange(GridBalance.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Blue;
                            }
                            if (SelectDataAudit1.Tables[1].Rows[i][6].ToString() == "TotalHead")
                            {
                                CellRange rg = GridBalance.GetCellRange(GridBalance.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Red;

                            }
                            if (SelectDataAudit1.Tables[1].Rows[i][6].ToString() == "SubSubHead")
                            {
                                CellRange rg = GridBalance.GetCellRange(GridBalance.Rows.Count - 1, 1);
                                rg.StyleNew.ForeColor = Color.Purple;

                            }

                       
                            progressBar1.PerformStep();
                        }
                    }

                    GridBalance.AutoSizeCols();
                    GridBalance.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                    GridBalance.Cols[0].Width = 100;
                    GridBalance.Cols[1].Width = 500;
                    GridBalance.Cols[2].Width = 200;
                    GridBalance.Cols[3].Width = 200;
                    GridBalance.Cols[4].Width = 200;
                    GridBalance.Cols[5].Visible = false;
                    GridBalance.Cols[4].Visible = false;
                    GridBalance.Cols[6].Width = 200;
                    GridBalance.Cols[6].Visible = true;




                   
                   
                    progressBar1.Visible = false;
                    BtnSExport.Visible = true;
                   // lblloading.Visible = false;
                    
                }
                else
                {
                    MessageBox.Show("Enter To Date", CompanyName);
                    TxtToDate.Focus();
                }
            }
            else
            {
                MessageBox.Show("Enter From Date", CompanyName);
                TxtFromDate.Focus();
            }
        }

        public void tbforprofitandloss()
        {
            //string StrSql;
            string sql = "";
            sql = "delete from Tbl_AuditBalanceSheet";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            DataTable SelectDtData2 = new DataTable();
            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;

            SelectDtData = BL.SelectAccountTrail("SelectDt", ACC);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    AccCode = SelectDtData.Rows[i]["AccCode"].ToString();
                    accmode = SelectDtData.Rows[i]["FlagCrDr"].ToString();
                    AccName = SelectDtData.Rows[i]["AccName"].ToString();
                    AccYr = SelectDtData.Rows[i]["AccYear"].ToString();
                    SchCategory = SelectDtData.Rows[i]["schcategory"].ToString();
                    //string a="aa cc"
                    //    a.to

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income") || (SchCategory == "Investments"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        Callincome();
                        SelectDtData2 = BL.SelectCallInsertAudit("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses") )
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {

                        CallcashBank();
                        SelectDtData2 = BL.SelectCallInsertAudit("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                    }
                }
            }
        }

        public void Callincome()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;

            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            string OpenCrdr = "";

            SelectDtData = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {

                    if (SelectDtData.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString()));
                        }

                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }

                    FLAGCRDR = SW.SWGet_NameTwo("FlagCrDr", "Tbl_Account", "AccCode", AccCode,"AccYear",MdlAuto.StrAccYear);
                    OpenCrdr = SW.SWGet_NameTwo("OpenCrDr", "Tbl_Account", "AccCode", AccCode,"AccYear",MdlAuto.StrAccYear);
                    if (FLAGCRDR != OpenCrdr.ToString().Substring(0, 1))
                    {
                        Total = temp2 - (temp + temp1);
                    }
                    else
                    {
                        Total = temp - temp1 + temp2;
                    }
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                }
            }
        }

        public void CallcashBank()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;
            DataTable SelectDtData1 = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            SelectDtData1 = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData1.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData1.Rows.Count; i++)
                {

                    if (SelectDtData1.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData1.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData1.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString()));
                        }
                        else
                        {
                            temp1 = temp1 + 0;
                        }
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }

                    string OpenCrDr = "";
                    FLAGCRDR = SW.SWGet_NameTwo("FlagCrDr", "Tbl_Account", "AccCode", AccCode, "AccYear", MdlAuto.StrAccYear);
                    OpenCrDr = SW.SWGet_NameTwo("OpenCrDr", "Tbl_Account", "AccCode", AccCode, "AccYear", MdlAuto.StrAccYear);
                    if (FLAGCRDR != OpenCrDr.ToString().Substring(0, 1))
                    {
                        Total = temp - temp1 + temp2;
                    }
                    else
                    {
                        Total = temp + temp1 - temp2;
                    }
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                    //Total = temp + temp1 - temp2;

                }
            }

        }

        private void GrdAuditBalanceSheet_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAuditBalanceSheet, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (Convert.ToString(GrdAuditBalanceSheet.CurrentRow.Cells[0].Value) == "")
                    {
                        SW.STRowDelete(GrdAuditBalanceSheet);
                    }
                }
                SW.SWRowHeaderNo(GrdAuditBalanceSheet);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAuditBalanceSheet_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAuditBalanceSheet);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAuditBalanceSheet_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAuditBalanceSheet);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProfit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdProfit.CurrentRow.Cells[1].Value) != "" && GrdProfit.CurrentCell.ColumnIndex == 2)
            {
                ShowSchedules(Convert.ToString(GrdProfit.CurrentRow.Cells[1].Value));
            }
        }
        private void ShowSchedules(String Flag)
        {
            pnlProfit.Visible = true;
            pnlProfit.BringToFront();
            lblhead1.Text = Convert.ToString(Flag);
            //lblsch1.Text = Convert.ToString(GrdProfit.CurrentRow.Cells[2].Value);


            GrdPrdSch.Rows.Count = 4;
            GrdPrdSch.Rows.Fixed = 4;
            GrdPrdSch.Cols.Count = 7;

            GrdPrdSch.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdPrdSch.AllowDragging = AllowDraggingEnum.Both;
            GrdPrdSch.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < GrdPrdSch.Cols.Count; i++)
                GrdPrdSch.Cols[i].AllowMerging = true;
            for (int i = 0; i < GrdPrdSch.Rows.Fixed; i++)
                GrdPrdSch.Rows[i].AllowMerging = true;

            for (int i = 0; i < GrdPrdSch.Cols.Count; i++)
                GrdPrdSch[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
            for (int i = 0; i < GrdPrdSch.Cols.Count; i++)
                GrdPrdSch[1, i] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtToDate.Text).ToString("dd / MMM / yyyy");
            for (int i = 0; i < GrdPrdSch.Cols.Count; i++)
                GrdPrdSch[2, i] = "Profit & Loss Statement";



            GrdPrdSch[3, 0] = "Sl No";
            GrdPrdSch[3, 1] = "Account Code";
            GrdPrdSch[3, 2] = "Account Name";
            GrdPrdSch[3, 3] = "Amount At the End of Current Year";
            GrdPrdSch[3, 4] = "Amount at the End of Previous Year";
            GrdPrdSch[3, 5] = "Credit/Debit";
            GrdPrdSch[3, 6] = "Schedule";


            GrdPrdSch.Rows[0].AllowMerging = true;
            GrdPrdSch.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdPrdSch.Rows[1].AllowMerging = true;
            GrdPrdSch.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdPrdSch.Rows[2].AllowMerging = true;
            GrdPrdSch.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdPrdSch.Rows[3].AllowMerging = true;
            GrdPrdSch.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            GrdPrdSch.ExtendLastCol = true;

            GrdPrdSch.Tree.Style = TreeStyleFlags.Simple;
            GrdPrdSch.Tree.Column = 0;



            DataSet SelectDataProfit = new DataSet();
            SelectDataProfit = BL.SelectAuditProfit(Flag,txtAccYearN.Text);
            //GrdSchProfit.Rows.Clear();
            if (SelectDataProfit.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < SelectDataProfit.Tables[0].Rows.Count; i++)
                {

                    GrdPrdSch.Rows.Add();

                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 0] = SelectDataProfit.Tables[0].Rows[i][0].ToString();
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 1] = SelectDataProfit.Tables[0].Rows[i][3].ToString();
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 2] = SelectDataProfit.Tables[0].Rows[i][4].ToString();
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 3] = SW.CurrencyFormat(Convert.ToDouble(SelectDataProfit.Tables[0].Rows[i][5].ToString()), false, 2, "");
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 4] = SelectDataProfit.Tables[0].Rows[i][6].ToString();
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 6] = SelectDataProfit.Tables[0].Rows[i][2].ToString();
                    GrdPrdSch[GrdPrdSch.Rows.Count - 1, 5] = SelectDataProfit.Tables[0].Rows[i]["ClosingType"].ToString();
                }
            }

            GrdPrdSch.AutoSizeCols();
            GrdPrdSch.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
            GrdPrdSch.Cols[0].Width = 100;
            GrdPrdSch.Cols[1].Width = 200;
            GrdPrdSch.Cols[2].Width = 400;
            GrdPrdSch.Cols[3].Width = 200;
            GrdPrdSch.Cols[4].Width = 200;
            GrdPrdSch.Cols[5].Width = 200;
            GrdPrdSch.Cols[6].Width = 200;
            GrdPrdSch.Cols[4].Visible = false;
            GrdPrdSch.Cols[6].Visible = true;
        }

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            pnlProfit.Visible = false;
            //GrdProfit.Visible = true;
        }

        private void GrdSchProfit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdSchProfit.CurrentRow.Cells[0].Value) != "" && GrdSchProfit.CurrentCell.ColumnIndex == 0)
            {
                ShowLedger(Convert.ToString(GrdSchProfit.CurrentRow.Cells[0].Value), 0);
            }
        }
        private void ShowLedger(String AccountCode, int Flag)
        {
            if (AccountCode != "")
            {

                string sql = "";
                string LedgerName = "";
                sql = "delete from tbl_ACledgerBAL";
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                con = SW.SwotConnection();
                con.Open();
                DataSet dsAccount = new DataSet();
                SqlDataAdapter da = new SqlDataAdapter();
                sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + AccountCode + "' and accyear='" + MdlAuto.StrAccYear + "'";
                da = new SqlDataAdapter(sql, con);
                da.Fill(dsAccount, "Tbl_Account");
                if (dsAccount.Tables[0].Rows.Count > 0)
                {
                    LedgerName = dsAccount.Tables[0].Rows[0]["Fallsunder"].ToString();
                }
                if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Investments"))
                {
                    //if (ChkOpen.Checked == true)
                    //{
                    calincome(AccountCode);
                    //}
                    transfertotable(AccountCode);
                }
                else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses"))
                {
                    //if (ChkOpen.Checked == true)
                    //{
                    calcashbank(AccountCode);
                    //}
                    transfertotable(AccountCode);
                }
                con.Close();
                String strFormula = "";

                if (Flag == 0)
                {
                    FrmRptView FrmRptView = new FrmRptView("Reports//Ledgerbal.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "Ledger");
                    FrmRptView.Show();
                }

            }
        }


        public void calcashbank(string LedgerCode)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));


            string strsql = "";
            string FLAGCRDR = "";
            string FlagOpenCrDr = "";

            FLAGCRDR = SW.SWGet_NameTwo("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear);
            FlagOpenCrDr = SW.SWGet_NameTwo("OpenCrDr", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear);

            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            dsOpen = new DataSet();
            daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
            {
                OpenBalance = opbal - OpenDbAmount - OpenCrAmount;
            }
            else
            {
                OpenBalance = (opbal + OpenDbAmount) - OpenCrAmount;
            }


            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }

            //DbAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
           

            Balance = (OpenBalance + DbAmount) - CrAmount;
            
            //  Total = temp + temp1 - temp2;
            // }

            //  Balance = ((opbal) + (DbAmount)) - (CrAmount);


        }
        public void calincome(String LedgerCode)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;
            string FLAGCRDR = "";
            string FlagOpenCrDr = "";
            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));

            FLAGCRDR = SW.SWGet_NameTwo("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear);

            FlagOpenCrDr = SW.SWGet_NameTwo("OpenCrDr", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear);

            string strsql = "";
            //string FLAGCRDR = "";

            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            dsOpen = new DataSet();
            daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
            {
                OpenBalance = (opbal + OpenDbAmount) - OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }
            //Total = temp - temp1 + temp2;

            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
            //DbAmount =  Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry",TxtAccountCode.Text, "AccYear",  MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));


            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{

            Balance = OpenBalance - DbAmount + CrAmount;
           
            //}

            //  Total = temp - temp1 + temp2;
            //Balance = opbal - DbAmount + CrAmount;

        }
        public void transfertotable(string LedgerCode)
        {
            string AccType = "";
            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
           
                sql = "Select openbal,opendate,schcategory,accname,FallsUnder from Tbl_Account where AccCode='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";
                da1 = new SqlDataAdapter(sql, con);
                da1.Fill(dsnew, "Tbl_Account");
                if (dsnew.Tables[0].Rows.Count > 0)
                {
                    if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Current Liabilities") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Fixed Liabilities") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Incomes") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Incomes") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Income"))
                    {
                        //TxtAccountCode.Text + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                        AccType = LedgerCode + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                        //sql = "insert into tbl_ACledgerBAL(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";
                        sql = "insert into tbl_ACledgerBAL(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + LedgerCode + "S" + "',0)";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                    else if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Current Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Fixed Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Expenses") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Expenses") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Expenses"))
                    {
                        AccType = LedgerCode + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                        //sql = "insert into tbl_ACledgerBAL(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";
                        sql = "insert into tbl_ACledgerBAL(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + LedgerCode + "S" + "',0)";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }

                }
            
            AccType = LedgerCode + " - " + SW.SWGet_Name("AccName", "Tbl_Account", "accCode", LedgerCode);
            int intcnt = 0;
            DataSet ds1 = new DataSet();
            SqlDataAdapter da2 = new SqlDataAdapter();
            sql = "select dbentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where crentry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da2 = new SqlDataAdapter(sql, con);
            da2.Fill(ds1, "Tbl_Account");
            intcnt = ds1.Tables[0].Rows.Count;
            string strAccname = "";
            for (int intinc = 0; intinc < intcnt; intinc++)
            {
                strAccname = SW.SWGet_Name("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc]["dbentry"].ToString());
                string strflagg = "";
                if (ds1.Tables[0].Rows[intinc].ItemArray[5].Equals(DBNull.Value))
                {
                    strflagg = "";
                }
                else
                {
                    strflagg = ds1.Tables[0].Rows[intinc].ItemArray[5].ToString();
                }
                sql = "insert into tbl_ACledgerBAL (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno ) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[0] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1])) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + (AccType.ToString().ToUpper()) + "','C','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + strflagg + "','" + strAccname + "','" + LedgerCode + "S" + "')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
            }
            ds1 = new DataSet();
            sql = "select crentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where dbentry='" + (LedgerCode) + "' And AccYear='" + MdlAuto.StrAccYear + "'and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds1, "Tbl_Account");
            intcnt = ds1.Tables[0].Rows.Count;
            for (int intinc = 0; intinc < intcnt; intinc++)
            {
                string strflagg = "";
                if (ds1.Tables[0].Rows[intinc].ItemArray[5].Equals(DBNull.Value))
                {
                    strflagg = "";
                }
                else
                {
                    strflagg = ds1.Tables[0].Rows[intinc].ItemArray[5].ToString();
                }
                strAccname = SW.SWGet_Name("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc]["crentry"].ToString());
                sql = "insert into tbl_ACledgerBAL (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno ) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[0] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1].ToString())) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + AccType.ToString().ToUpper() + "','D','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + strflagg + "','" + strAccname + "','" + LedgerCode + "S" + "')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
            }
            //if (ChkOpen.Checked == true)
            //{
            clbal(LedgerCode);
            //}
        }
        public void clbal(string LedgerCode)
        {
            string ledgername;
            string sql;
            DataSet ds = new DataSet();
            SqlDataAdapter da = new SqlDataAdapter();
            sql = "select schcategory,AccName,FallsUnder from Tbl_Account where AccCode='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";
            da = new SqlDataAdapter(sql, con);
            da.Fill(ds, "Tbl_Account");
            if (ds.Tables[0].Rows.Count > 0)
            {
                ledgername = ds.Tables[0].Rows[0].ItemArray[2].ToString();
                if ((ledgername == "Current Liabilities") || (ledgername == "Fixed Liabilities") || (ledgername == "Direct Incomes") || (ledgername == "Indirect Incomes") || (ledgername == "Trading Income") || (ledgername == "Investments"))
                {
                    sql = "insert into tbl_ACledgerBAL (acccode,particulars, amount,  dat, acctype, flagdc,datT,accname,saleshd,ledno ) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "','" + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','D','" + Convert.ToDateTime(DateTime.Now.ToString()).ToString("MM/dd/yyyy") + "','" + LedgerCode + "','" + LedgerCode + "S" + "','Z30000')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
                else if ((ledgername == "Current Assets") || (ledgername == "Fixed Assets") || (ledgername == "Indirect Expenses") || (ledgername == "Direct Expenses") || (ledgername == "Trading Expenses"))
                {
                    sql = "insert into tbl_ACledgerBAL (acccode,particulars, amount,  dat, acctype, flagdc,datT ,accname,saleshd,ledno) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "','" + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','C','" + Convert.ToDateTime(DateTime.Now).ToString("MM/dd/yyyy") + "','" + LedgerCode + "','" + LedgerCode + "S" + "','Z30000')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {

        }

        private void GrdAuditBalanceSheet_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdAuditBalanceSheet.CurrentRow.Cells[1].Value) != "" && GrdAuditBalanceSheet.CurrentCell.ColumnIndex == 2)
            {
                ShowSchedules1(Convert.ToString(GrdAuditBalanceSheet.CurrentRow.Cells[1].Value));
            }
        }
        private void ShowSchedules1(String Flag)
        {
            pnlbalansheet.Visible = true;
            pnlbalansheet.BringToFront();
            lblHead.Text = Flag;

            GrdBalSch.Rows.Count = 4;
            GrdBalSch.Rows.Fixed = 4;
            GrdBalSch.Cols.Count = 7;

            GrdBalSch.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdBalSch.AllowDragging = AllowDraggingEnum.Both;
            GrdBalSch.AllowFreezing = AllowFreezingEnum.Both;

            for (int i = 0; i < GrdBalSch.Cols.Count; i++)
                GrdBalSch.Cols[i].AllowMerging = true;
            for (int i = 0; i < GrdBalSch.Rows.Fixed; i++)
                GrdBalSch.Rows[i].AllowMerging = true;

            for (int i = 0; i < GrdBalSch.Cols.Count; i++)
                GrdBalSch[0, i] = SW.strCompanyName.ToUpper() +SW.AccountYear().ToString();
            for (int i = 0; i < GrdBalSch.Cols.Count; i++)
                GrdBalSch[1, i] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtToDate.Text).ToString("dd / MMM / yyyy");
            for (int i = 0; i < GrdBalSch.Cols.Count; i++)
                GrdBalSch[2, i] = "Profit & Loss Statement";



            GrdBalSch[3, 0] = "Sl No";
            GrdBalSch[3, 1] = "Account Code";
            GrdBalSch[3, 2] = "Account Name";
            GrdBalSch[3, 3] = "Amount At the End of Current Year";
            GrdBalSch[3, 4] = "Amount at the End of Previous Year";
            GrdBalSch[3, 5] = "Credit/Debit";
            GrdBalSch[3, 6] = "Schedule";


            GrdBalSch.Rows[0].AllowMerging = true;
            GrdBalSch.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdBalSch.Rows[1].AllowMerging = true;
            GrdBalSch.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdBalSch.Rows[2].AllowMerging = true;
            GrdBalSch.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdBalSch.Rows[3].AllowMerging = true;
            GrdBalSch.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            GrdBalSch.ExtendLastCol = true;

            GrdBalSch.Tree.Style = TreeStyleFlags.Simple;
            GrdBalSch.Tree.Column = 0;



            DataSet SelectDataProfit = new DataSet();
            SelectDataProfit = BL.SelectAuditProfit(Flag, txtAccYearN.Text);
            //GrdSchProfit.Rows.Clear();
            if (SelectDataProfit.Tables[1].Rows.Count > 0)
            {
                for (int i = 0; i < SelectDataProfit.Tables[1].Rows.Count; i++)
                {

                    GrdBalSch.Rows.Add();

                    GrdBalSch[GrdBalSch.Rows.Count - 1, 0] = SelectDataProfit.Tables[1].Rows[i][0].ToString();
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 1] = SelectDataProfit.Tables[1].Rows[i][3].ToString();
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 2] = SelectDataProfit.Tables[1].Rows[i][4].ToString();
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 3] = SW.CurrencyFormat(Convert.ToDouble(SelectDataProfit.Tables[1].Rows[i][5].ToString()), false, 2, "");
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 4] = SelectDataProfit.Tables[1].Rows[i][6].ToString();
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 6] = SelectDataProfit.Tables[1].Rows[i][2].ToString();
                    GrdBalSch[GrdBalSch.Rows.Count - 1, 5] = SelectDataProfit.Tables[1].Rows[i]["ClosingType"].ToString();
                }
            }

            GrdBalSch.AutoSizeCols();
            GrdBalSch.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
            GrdPrdSch.Cols[0].Width = 100;
            GrdPrdSch.Cols[1].Width = 200;
            GrdPrdSch.Cols[2].Width = 400;
            GrdPrdSch.Cols[3].Width = 200;
            GrdPrdSch.Cols[4].Width = 200;
            GrdPrdSch.Cols[5].Width = 200;
            GrdPrdSch.Cols[6].Width = 200;
            GrdBalSch.Cols[4].Visible = false;
            GrdBalSch.Cols[6].Visible = true;
        }

        private void grdbalancesheet_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(grdbalancesheet.CurrentRow.Cells[0].Value) != "" && grdbalancesheet.CurrentCell.ColumnIndex == 0)
            {

                ShowLedger(Convert.ToString(grdbalancesheet.CurrentRow.Cells[0].Value), 0);
            }
        }

        private void btnOk_Click(object sender, EventArgs e)
        {

            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataTable DataAllocate1 = new DataTable();
            DataTable DataAllocate3 = new DataTable();
            DataRow Datarow = null;
            string sql="";
            con = SW.SwotConnection();
            con.Open();
            sql = "delete from Tbl_AuditBalanceindSchDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            Data.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            Data.Columns.Add(new DataColumn("AccCode", typeof(string)));
            Data.Columns.Add(new DataColumn("AccName", typeof(string)));
            Data.Columns.Add(new DataColumn("Schedule", typeof(string)));
            Data.Columns.Add(new DataColumn("CurrentPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("PreviousPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("TitleHead", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdSchProfit.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccountingYear.Text;
                Datarow["AccCode"] = GrdSchProfit.Rows[i].Cells[0].Value;
                Datarow["AccName"] = GrdSchProfit.Rows[i].Cells[1].Value;
                Datarow["Schedule"] = GrdSchProfit.Rows[i].Cells[2].Value;
                Datarow["CurrentPeriodAmount"] = GrdSchProfit.Rows[i].Cells[3].Value;
                Datarow["PreviousPeriodAmount"] = GrdSchProfit.Rows[i].Cells[4].Value;
                Datarow["TitleHead"] = lblhead1.Text;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate3 = Data;
            }

            dt = BL.InsertAudit(TxtEntryNo.Text + '/' + TxtAccountingYear.Text, TxtEntryDate.Text, TxtAccountingYear.Text, IncNo.ToString(),
               TxtFromDate.Text, TxtToDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
               "IndSchedule", DataAllocate, DataAllocate1, DataAllocate3);
           
            string strFormula = "";

            FrmRptView frmrep1 = new FrmRptView("Reports//schind.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
            frmrep1.Show();

            pnlProfit.Visible = false;
            GrdProfit.Visible = true;
        }

        private void btnbCancel_Click(object sender, EventArgs e)
        {
            pnlbalansheet.Visible = false;
            //GrdAuditBalanceSheet.Visible = true;
        }

        private void btnbOk_Click(object sender, EventArgs e)
        {
            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataTable DataAllocate1 = new DataTable();
            DataTable DataAllocate3 = new DataTable();
            DataRow Datarow = null;
            string sql = "";
            con = SW.SwotConnection();
            con.Open();
            sql = "delete from Tbl_AuditBalanceindSchDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            Data.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            Data.Columns.Add(new DataColumn("AccCode", typeof(string)));
            Data.Columns.Add(new DataColumn("AccName", typeof(string)));
            Data.Columns.Add(new DataColumn("Schedule", typeof(string)));
            Data.Columns.Add(new DataColumn("CurrentPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("PreviousPeriodAmount", typeof(string)));
            Data.Columns.Add(new DataColumn("TitleHead", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < grdbalancesheet.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccountingYear.Text;
                Datarow["AccCode"] = grdbalancesheet.Rows[i].Cells[0].Value;
                Datarow["AccName"] = grdbalancesheet.Rows[i].Cells[1].Value;
                Datarow["Schedule"] = grdbalancesheet.Rows[i].Cells[2].Value;
                Datarow["CurrentPeriodAmount"] = grdbalancesheet.Rows[i].Cells[3].Value;
                Datarow["PreviousPeriodAmount"] = grdbalancesheet.Rows[i].Cells[4].Value;
                Datarow["TitleHead"] = lblHead.Text;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate3 = Data;
            }

            dt = BL.InsertAudit(TxtEntryNo.Text + '/' + TxtAccountingYear.Text, TxtEntryDate.Text, TxtAccountingYear.Text, IncNo.ToString(),
               TxtFromDate.Text, TxtToDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
               "IndSchedule", DataAllocate, DataAllocate1, DataAllocate3);

            string strFormula = "";

            FrmRptView frmrep1 = new FrmRptView("Reports//schind.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
            frmrep1.Show();
            
            
            pnlbalansheet.Visible = false;
            GrdAuditBalanceSheet.Visible = true;
        }

        private void btnSchReport_Click(object sender, EventArgs e)
        {
            string strFormula = "";

            FrmRptView frmrep1 = new FrmRptView("Reports//schreport.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
            frmrep1.Show();
        }

        private void btnBalSchReport_Click(object sender, EventArgs e)
        {
            string strFormula = "";

            FrmRptView frmrep1 = new FrmRptView("Reports//schreport.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
            frmrep1.Show();
        }

        private void btnBalview_Click(object sender, EventArgs e)
        {
            try
            {
                string sql;
                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceSheetHt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();


                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceSheetDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();


                con = SW.SwotConnection();
                con.Open();
                sql = "delete from Tbl_AuditBalanceProfitDt where substring(entryno,6,9)='" + TxtAccountingYear.Text + "'";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                CodeGen();
                //if (BtnSubmit.Text == "&Submit")
                //{
                    StrAction = "Save";
                //}
                //else
                //{
                //    StrAction = "Update";
                //}
                if (TxtEntryNo.Text == "")
                {
                    MessageBox.Show("Entry No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdAuditBalanceSheet))
                        {
                            //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //{
                                ChangeRecord(StrAction);
                            //}
                        }
                        String strFormula = "";

                        strFormula = "";

                        FrmRptView frmrep = new FrmRptView("Reports//balsheet.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
                        frmrep.Show();

                        //strFormula = "";

                        //FrmRptView frmrep1 = new FrmRptView("Reports//profit.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "");
                        //frmrep1.Show();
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

        private void GrdTrial_Click(object sender, EventArgs e)
        {

        }

        private void GrdTrial_Click_1(object sender, EventArgs e)
        {
            
        }

        private void GrdTrial_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), 1].ToString() == "Opening Stock Value")
                {
                    String StartDt = "";
                    String EndDt = "";
                    StartDt = "01/" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/yyyy");
                    EndDt = "30/" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/yyyy");
                    if (StartDt == "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)))
                    {
                        DataGridViewCellEventArgs e1 = new DataGridViewCellEventArgs(0, 0);
                        FrmAccountMaster AccountMaster = new FrmAccountMaster();
                        AccountMaster.LedgerCall("A00095", e, e1);
                        AccountMaster.StartPosition = FormStartPosition.CenterParent;
                        AccountMaster.Show(this);
                    }
                    else
                    {

                        StartDt = "01/" + Convert.ToDateTime(TxtFromDate.Text).AddMonths(-1).ToString("MM/yyyy");
                        EndDt = "30/" + Convert.ToDateTime(TxtFromDate.Text).AddMonths(-1).ToString("MM/yyyy");
                        //FrmStockValuation StockValuation = new FrmStockValuation();
                        //StockValuation.StockValuationCall(StartDt, EndDt, "", e);
                        //StockValuation.StartPosition = FormStartPosition.CenterParent;
                        //StockValuation.Show(this);
                    }
                }
                else if (GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), 1].ToString() == "Closing Stock Value")
                {
                    String StartDt = "";
                    StartDt = "01/" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/yyyy");
                    //FrmStockValuation StockValuation = new FrmStockValuation();
                    //StockValuation.StockValuationCall(StartDt, TxtToDate.Text, "", e);
                    //StockValuation.StartPosition = FormStartPosition.CenterParent;
                    //StockValuation.Show(this);
                }
                else
                {
                    ShowSchedules(GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), 1].ToString());
                }
            }
        }

        private void GrdPrdSch_Click(object sender, EventArgs e)
        {

        }

        private void GridBalance_Click(object sender, EventArgs e)
        {

        }

        private void GridBalance_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                ShowSchedules1(GridBalance[Convert.ToInt16(GridBalance.Row.ToString()), 1].ToString());
            }
        }

        private void GrdTrial_DoubleClick(object sender, EventArgs e)
        {
            ShowSchedules(GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), 1].ToString());
        }

        private void GridBalance_DoubleClick(object sender, EventArgs e)
        {
            ShowSchedules1(GridBalance[Convert.ToInt16(GrdTrial.Row.ToString()), 1].ToString());
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(tabControl1, e);
            base.OnKeyDown(e);

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPrdSch.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void GrdPrdSch_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (Convert.ToString(GrdPrdSch[GrdPrdSch.RowSel, 1]) != string.Empty)
                {
                    FrmLedger Ledger = new FrmLedger();
                    Ledger.TrailBalanceCall(TxtFromDate.Text, TxtToDate.Text, Convert.ToString(GrdPrdSch[GrdPrdSch.RowSel, 1]), e);
                    Ledger.StartPosition = FormStartPosition.CenterParent;
                    Ledger.Show(this);
                }
            }
        }

        private void GrdBalSch_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (Convert.ToString(GrdBalSch[GrdBalSch.RowSel, 1]) != string.Empty)
                {
                    FrmLedger Ledger = new FrmLedger();
                    Ledger.TrailBalanceCall(TxtFromDate.Text, TxtToDate.Text, Convert.ToString(GrdBalSch[GrdBalSch.RowSel, 1]), e); 
                    Ledger.StartPosition = FormStartPosition.CenterParent;
                    Ledger.Show(this);
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void BtnSExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdTrial.SaveExcel(sfd.FileName, "Profit&Loss", FileFlags.IncludeFixedCells);
                GridBalance.SaveExcel(sfd.FileName, "BalanceSheet", FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void PrintPl_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTrial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTrial.PrintGrid("Profit&Loss",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPageWidth);
        }

        private void PrintBalSheet_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridBalance.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridBalance.PrintGrid("BalanceSheet",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPageWidth);
        }

    }
}
