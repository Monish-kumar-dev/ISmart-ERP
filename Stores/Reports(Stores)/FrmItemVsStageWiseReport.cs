using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmItemVsStageWiseReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        public FrmItemVsStageWiseReport()
        {
            InitializeComponent();
        }

        private void FrmItemVsStageWiseReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GRDITEM);
            SW.SetFunctionalrights("Tool Maintenance", "Item Vs Stagewise Report");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
         
            if (MdlAuto.Rpt == 0)
            {
                LblEntryNo.Visible = true;
                label7.Visible = true;
                ChkallSubGroup.Visible = true;
                ChkMainGroupAll.Visible = true;
                ChkListMainGroup.Visible = true;
                ChklistSubgroup.Visible = true;

                LblCustomer.Visible = false;
                LblWono.Visible = false;
                TxtCustCode.Visible = false;
                TxtCustName.Visible = false;
                TxtWono.Visible = false;

                System.Data.DataTable Data = new System.Data.DataTable();
                Data = Bl.SelectItemStockVsStagewiseReport("MainGroup", "", "", "", "", "");
                ChkListMainGroup.DataSource = Data;
                ChkListMainGroup.DisplayMember = "MainGroupName";
                ChkListMainGroup.ValueMember = "MainGroupCode";

                Data = Bl.SelectItemStockVsStagewiseReport("Subgroup", "", "", "", "", "");
                ChklistSubgroup.DataSource = Data;
                ChklistSubgroup.DisplayMember = "SubGroupName";
                ChklistSubgroup.ValueMember = "SubGroupCode";
            }
            else if (MdlAuto.Rpt == 1)
            {
                LblEntryNo.Visible = false;
                label7.Visible = false;
                ChkallSubGroup.Visible = false;
                ChkMainGroupAll.Visible = false;
                ChkListMainGroup.Visible = false;
                ChklistSubgroup.Visible = false;
                LblCustomer.Visible = true;
                LblWono.Visible = true;
                TxtCustCode.Visible = true;
                TxtCustName.Visible = true;
                TxtWono.Visible = true;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GRDITEM.DataSource = null;
            GRDITEM.Rows = 1;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }

            if (MdlAuto.Rpt == 0)
            {
                System.Data.DataTable Data = new System.Data.DataTable();
                Data = Bl.SelectItemStockVsStagewiseReport("MainGroup", "", "", "", "", "");
                ChkListMainGroup.DataSource = Data;
                ChkListMainGroup.DisplayMember = "MainGroupName";
                ChkListMainGroup.ValueMember = "MainGroupCode";

                Data = Bl.SelectItemStockVsStagewiseReport("Subgroup", "", "", "", "", "");
                ChklistSubgroup.DataSource = Data;
                ChklistSubgroup.DisplayMember = "SubGroupName";
                ChklistSubgroup.ValueMember = "SubGroupCode";

                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, false);
                }
                for (int i = 0; i < ChklistSubgroup.Items.Count; i++)
                {
                    ChklistSubgroup.SetItemChecked(i, false);
                }
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GRDITEM.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":
                        if (MdlAuto.Rpt == 0)
                        {
                            SW.SWComSearch("ItemStockStageWiseReportCallSearch", "ItemCode", "ItemCode", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
                        }
                        else if (MdlAuto.Rpt == 1)
                        {
                            SW.SWComSearch("ItemStockStageWiseReportCallSearch", "ToolItemCode", "ItemCode", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
                        }
                        break;
                    case "WoNo":
                        SW.SWComSearch("ItemStockStageWiseReportCallSearch", "WoNo", "WoNo", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "WoNo":
                        TxtCustCode.Text = FrmViewNew.ListSubVar2;
                        TxtWono.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar1;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GRDITEM.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GRDITEM.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog | PrintGridFlags.FitToPageWidth);
             
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                DataTable DT = new DataTable();
                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("MainGroup", typeof(string)));

                foreach (var item in ChkListMainGroup.CheckedItems)
                {
                    var row = (item as DataRowView).Row;
                    DRow = DtData.NewRow();
                    DRow["MainGroup"] = row["MainGroupCode"];
                    DtData.Rows.Add(DRow);
                }

                System.Data.DataTable DtData1 = new System.Data.DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("MainGroup", typeof(string)));

                foreach (var item in ChklistSubgroup.CheckedItems)
                {
                    var row = (item as DataRowView).Row;
                    DRow1 = DtData1.NewRow();
                    DRow1["MainGroup"] = row["SubGroupCode"];
                    DtData1.Rows.Add(DRow1);
                }

                DataSet DS = new DataSet();
                DS.Tables.Add(DtData);
                DS.Tables.Add(DtData1);
                string XML = DS.GetXml();
                DT = Bl.SelectItemStockVsStagewiseReport("Process", DTP1.Text, DTP2.Text, TxtWono.Text, TxtItemCode.Text, XML);
                if (DT.Rows.Count > 0)
                {
                    //if (MdlAuto.Rpt == 0)
                    //{
                        GRDITEM.DataSource = null;
                        GRDITEM.DataSource = DT;
                        GRDITEM.AutoSizeCols();
                        //GRDITEM.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, GRDITEM.Rows - 1, 0, GRDITEM.Rows - 1, GRDITEM.Cols - 1, "RAMTECH");
                    
                    //}
                    //else if (MdlAuto.Rpt == 1)
                    //{
                    //    DataTable DTDATA = new DataTable();
                    //    DataTable dtAll = new DataTable();
                    //    DTDATA.Columns.Add(new DataColumn("Customer", typeof(string)));
                    //    DRow = DTDATA.NewRow();
                    //    DRow["Customer"] = "RamTech";
                    //    dtAll = DTDATA.Copy();
                    //    dtAll.Merge(DT);
                    //    GRDITEM.DataSource = null;
                    //    GRDITEM.DataSource = dtAll;
                    //    GRDITEM.AutoSizeCols();
                    //}
                }
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ChkMainGroupAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkMainGroupAll.Checked == true)
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, false);
                }
            }
        }

        private void ChkallSubGroup_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkallSubGroup.Checked == true)
            {
                for (int i = 0; i < ChklistSubgroup.Items.Count; i++)
                {
                    ChklistSubgroup.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChklistSubgroup.Items.Count; i++)
                {
                    ChklistSubgroup.SetItemChecked(i, false);
                }
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void TxtWono_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("WoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtWono_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WoNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWono_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemStockRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtWono_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtWono_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }
    }
}
