using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class frmGroupSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();
        SqlConnection con;

        public frmGroupSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);

        }

        private void frmGroupSummaryRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnShow_Click(object sender, EventArgs e)
        {
            try
            {
                String startDate;
                String endDate;
                Double ldblStkTotal=0;
                Double ldblOrdTotal=0;
                Double Openning = 0, Debit = 0, Credit = 0, Closing = 0;
                DataSet ds = new DataSet();
                if (Convert.ToDateTime(dtpFromDate.Value.ToString("yyyy-MM-dd")) > Convert.ToDateTime(dtpToDate.Value.ToString("yyyy-MM-dd")))
                {
                    MessageBox.Show("From date should not be greater than to date !!", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    return;
                }
                Cursor.Current = Cursors.WaitCursor;
                con = SW.SwotConnection();
                con.Open();

                startDate = dtpFromDate.Value.ToString("dd-MMM-yyyy");
                endDate = dtpToDate.Value.ToString("dd-MMM-yyyy");

                ds = BL.GetGroupSummary("", startDate, endDate, txtCode.Text, MdlAuto.StrAccYearNew);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    FlexGrpSum.Redraw = C1.Win.C1FlexGrid.Classic.RedrawSettings.flexRDNone;
                    FlexGrpSum.Rows = 4;
                    FlexGrpSum.FixedRows = 3;
                    FlexGrpSum.Cols = 8;
                    FlexGrpSum.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    FlexGrpSum.set_ColWidth(0, 100);
                    FlexGrpSum.set_ColWidth(1, 450);
                    //FlexGrpSum.set_ColWidth(1, 50);
                    FlexGrpSum[2, 0] = "Account Code";
                    FlexGrpSum[2, 1] = "Particulars";
                    FlexGrpSum[2, 2] = "Opening Balance";
                    FlexGrpSum[2, 3] = "Open Dr/Cr";
                    FlexGrpSum[2, 4] = "Debit";
                    FlexGrpSum[2, 5] = "Credit";
                    FlexGrpSum[2, 6] = "Closing Balance";
                    FlexGrpSum[2, 7] = "Closing Dr/Cr";
                    FlexGrpSum[3, 0] = "Total";
                    
                    FlexGrpSum.set_RowHeight(1, 40);
                    FlexGrpSum.set_RowHeight(2, 55);
                    FlexGrpSum.set_RowHidden(1, true);
                    FlexGrpSum.WordWrap = true;
                    FlexGrpSum.set_MergeRow(0, true);
                   // FlexGrpSum.set_MergeRow(3, true);

                    FlexGrpSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, FlexGrpSum.Cols - 1, true);

                    FlexGrpSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpData, FlexGrpSum.Rows - 1, 0, txtName.Text);
                    FlexGrpSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpData, FlexGrpSum.Rows - 1, 1, "GROUP SUMMARY FROM '" + dtpFromDate.Text + "' TO '" + dtpToDate.Text + "'");

                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                        {
                            FlexGrpSum.Rows += 1;
                            FlexGrpSum[FlexGrpSum.Rows - 1, 0] = ds.Tables[0].Rows[i]["AccCode"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 1] = ds.Tables[0].Rows[i]["Particulars"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 2] = ds.Tables[0].Rows[i]["Opening"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 3] = ds.Tables[0].Rows[i]["OpenType"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 4] = ds.Tables[0].Rows[i]["Current_Debit"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 5] = ds.Tables[0].Rows[i]["Current_Credit"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 6] = ds.Tables[0].Rows[i]["Closing"];
                            FlexGrpSum[FlexGrpSum.Rows - 1, 7] = ds.Tables[0].Rows[i]["CloseType"];
                            Openning = Openning + Convert.ToDouble(ds.Tables[0].Rows[i]["Opening"]);
                            Closing = Closing + Convert.ToDouble(ds.Tables[0].Rows[i]["Closing"]);
                            Credit = Credit + Convert.ToDouble(ds.Tables[0].Rows[i]["Current_Credit"]);
                            Debit = Debit + Convert.ToDouble(ds.Tables[0].Rows[i]["Current_Debit"]);
                            FlexGrpSum[3, 2] = Openning.ToString();
                            FlexGrpSum[3, 4] = Debit.ToString();
                            FlexGrpSum[3, 5] = Credit.ToString();
                            FlexGrpSum[3, 6] = Closing.ToString();
                            
                            
                            
                            //FlexGrpSum.set_MergeCol(0, true);
                            //FlexGrpSum.set_MergeCol(1, true);
                            //FlexGrpSum.set_MergeCol(2, true);
                            //FlexGrpSum.set_MergeCol(3, true);
                            //FlexGrpSum.set_MergeCol(4, true);
                            //FlexGrpSum.set_MergeCol(5, true);
                            //FlexGrpSum.set_MergeCol(6, true);
                            //FlexGrpSum.set_MergeCol(7, true);

                        }
                       
                    }
                    FlexGrpSum.Redraw = C1.Win.C1FlexGrid.Classic.RedrawSettings.flexRDDirect;
                }              
            }
            catch (Exception ex)
            {
                Cursor.Current = Cursors.Default;
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void rdoAll_CheckedChanged(object sender, EventArgs e)
        {
            
            txtCode.Text = String.Empty;
            txtName.Text = String.Empty;
            txtCode.Enabled = false;
            txtName.Enabled = false;
            FlexGrpSum.Rows = 0;
            FlexGrpSum.Rows = 1;
            FlexGrpSum.Cols = 1;
            FlexGrpSum.FixedRows = 1;
        }

        private void rdoDealer_CheckedChanged(object sender, EventArgs e)
        {
            txtCode.Text = String.Empty;
            txtName.Text = String.Empty;
            txtCode.Enabled = false;
            txtName.Enabled = true;
            FlexGrpSum.Rows = 0;
            FlexGrpSum.Rows = 1;
            FlexGrpSum.Cols = 1;
            FlexGrpSum.FixedRows = 1;
        }

        private void rdoASO_CheckedChanged(object sender, EventArgs e)
        {
            txtCode.Text = String.Empty;
            txtName.Text = String.Empty;
            txtCode.Enabled = false;
            txtName.Enabled = true;
            FlexGrpSum.Rows = 0;
            FlexGrpSum.Rows = 1;
            FlexGrpSum.Cols = 1;
            FlexGrpSum.FixedRows = 1;
        }

        private void txtName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("GroupName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupSum");
                    FrmV.ShowDialog(this);
                    //CodeGen();
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        public void Callsearch(string _strOpt)
        {
            //String StrSql;
            switch (_strOpt)
            {
                case "GroupName":
                    SW.SWComSearch("select distinct AccHead,SchCategory,FallsUnder,MainGroupName from viwaccsubgroupnew", "GroupName", "AccHead", "SchCategory", this, "", "Group Name", "Sch. Category", "Asc", "FallsUnder", "Falls Under", "MainGroupName", "Main Group Name", "", "", "", "", "", "", "", 0, "");
                    break;               
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "GroupName":
                        txtCode.Text = FrmView.listvar;
                        txtName.Text = FrmView.listvar;                        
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

        private void btnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexGrpSum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void txtCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("GroupName");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupSum");
            FrmV.ShowDialog(this);            
        }

        private void FlexGrpSum_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (Convert.ToString(FlexGrpSum[FlexGrpSum.RowSel, 0]) != string.Empty)
                {
                    FrmLedger Ledger = new FrmLedger();
                    Ledger.Show(this);
                    Ledger.TrailBalanceCall(dtpFromDate.Text, dtpToDate.Text, Convert.ToString(FlexGrpSum[FlexGrpSum.RowSel, 0]), e);
                }
            }
        }
       
    }
}
