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
    public partial class TurnOverReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();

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
        public TurnOverReport()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    progressBar1.Value = 1;
                    progressBar1.Maximum = 200;
                    progressBar1.Visible = true;
                    DataTable DtData = new DataTable();
                    DataTable DtData1 = new DataTable();
                    DataRow DRow = null;
                    DataRow DRow1 = null;
                    DtData.Columns.Add(new DataColumn("State", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("Category", typeof(string)));

                    string[] miList = ChkListState.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();
                    string[] miList1 = ChkListCat.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();

                    for (int i = 0; i < miList.Length; i++)
                    {
                        DRow = DtData.NewRow();
                        DRow["State"] = miList[i].ToString();
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }

                    for (int i = 0; i < miList1.Length; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["Category"] = miList1[i].ToString();
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }

                    if (miList.Length > 0)
                    {
                        if (miList1.Length > 0)
                        {
                            progressBar1.PerformStep();
                            BtnProcess.Enabled = false;
                            LoadReport();
                            BtnProcess.Enabled = true;
                            progressBar1.Value = 200;
                            progressBar1.Visible = false;
                        }
                        else
                        {
                            MessageBox.Show("Please Specify Atleast One Category");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Specify Atleast One State");
                    }
                }
            }
            catch (Exception ex)
            {
                BtnProcess.Enabled = true;
                MessageBox.Show(""+ex);
            }
        }

        private void LoadReport()
        {
            progressBar1.Value = 10;
            GridTrade.Cols = 19;
            GridTrade.Rows = 1;
            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
            DataTable DS3 = new DataTable();
            GridTrade.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GridTrade.Cols - 1, true);
            GridTrade.Tree.Style = TreeStyleFlags.Simple;
            GridTrade.Tree.Column = 0;
            //set merging, dragging and freezing permissions
            GridTrade.AllowMerging = AllowMergingEnum.RestrictCols;
            GridTrade.AllowDragging = AllowDraggingEnum.None;
            GridTrade.AllowFreezing = AllowFreezingEnum.None;
            GridTrade.AllowSorting = AllowSortingEnum.None;
            GridTrade[0, 0] = "State";
            GridTrade[0, 1] = "Category";
            GridTrade[0, 2] = "Total Base";
            GridTrade[0, 3] = "Sch. Disc";
            GridTrade[0, 4] = "Free Value";
            GridTrade[0, 5] = "Cash Disc";
            GridTrade[0, 6] = "Spl. Disc";
            GridTrade[0, 7] = "Net Taxable Value";
            GridTrade[0, 8] = "Tax Value";
            GridTrade[0, 9] = "Sales Return";
            GridTrade[0, 10] = "Rev. in Free Val.";
            GridTrade[0, 11] = "Gross Value";
            GridTrade[0, 12] = "% Of Share";
            GridTrade[0, 13] = "Excise In Net Value";
            GridTrade[0, 14] = "Trade Accruals";
            GridTrade[0, 15] = "Actual Net Val.";
            GridTrade[0, 16] = "COGS Value";
            GridTrade[0, 17] = "IGM";
            GridTrade[0, 18] = "IGM(%)";
            GridTrade.set_ColWidth(0, 200);
            GridTrade.set_ColWidth(1, 180);
            GridTrade.set_ColWidth(2, 150);
            GridTrade.set_ColWidth(3, 150);
            GridTrade.OutlineCol = 0;
            progressBar1.Value = 20;
            DS1 = BL.SelectTurnoverReport("ProcessState", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, DtAllocate, DtAllocate1);
            progressBar1.Value = 100;
            DS2 = BL.SelectTurnoverReport("ProcessCategory", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, DtAllocate, DtAllocate1);
            progressBar1.Value = 120;
            DS3 = BL.SelectTurnoverReport("ProcessTotal", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, DtAllocate, DtAllocate1);
            progressBar1.Value = 170;
            if (DS1.Rows.Count > 0)
            {
                GridTrade.FrozenCols = 1;
                GridTrade.OutlineCol = 0;
          
                for (int i = 0; i < DS1.Rows.Count; i++)
                {
                    GridTrade.Rows = GridTrade.Rows + 1;
                    GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                    GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                    GridTrade[GridTrade.Rows - 1, 0] = DS1.Rows[i]["state"].ToString();

                    if (DS2.Rows.Count > 0)
                    {
                        for (int j = 0; j < DS2.Rows.Count; j++)
                        {
                            if (DS1.Rows[i]["state"].ToString() == DS2.Rows[j]["state"].ToString())
                            {
                                GridTrade.Rows = GridTrade.Rows + 1;
                                GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 1);
                                GridTrade[GridTrade.Rows - 1, 1] = DS2.Rows[j]["SubGroupName"].ToString();
                                GridTrade[GridTrade.Rows - 1, 2] = DS2.Rows[j]["GrandTotal"].ToString();
                                GridTrade[GridTrade.Rows - 1, 3] = DS2.Rows[j]["PackingAmt"].ToString();
                                GridTrade[GridTrade.Rows - 1, 4] = DS2.Rows[j]["FreeValue"].ToString();
                                GridTrade[GridTrade.Rows - 1, 5] = DS2.Rows[j]["CashDiscount"].ToString();
                                GridTrade[GridTrade.Rows - 1, 6] = DS2.Rows[j]["SplDisc"].ToString();
                                GridTrade[GridTrade.Rows - 1, 7] = DS2.Rows[j]["NetTaxableValue"].ToString();
                                GridTrade[GridTrade.Rows - 1, 8] = DS2.Rows[j]["TaxAmount"].ToString();
                                GridTrade[GridTrade.Rows - 1, 9] = DS2.Rows[j]["SalesReturn"].ToString();
                                GridTrade[GridTrade.Rows - 1, 10] = DS2.Rows[j]["RevFreeAmt"].ToString();
                                GridTrade[GridTrade.Rows - 1, 11] = DS2.Rows[j]["CrossValue"].ToString();
                                GridTrade[GridTrade.Rows - 1, 12] = Convert.ToDouble(Convert.ToDouble(DS2.Rows[j]["CrossValue"]) / Convert.ToDouble(DS3.Rows[0]["CrossValue"]) * 100).ToString("F2");
                                GridTrade[GridTrade.Rows - 1, 13] = DS2.Rows[j]["ExciseNetValue"].ToString();
                                if (Convert.ToString(DS2.Rows[j]["Trade"]) == "")
                                {
                                    GridTrade[GridTrade.Rows - 1, 14] = 0.00;
                                }
                                else
                                {
                                    GridTrade[GridTrade.Rows - 1, 14] = DS2.Rows[j]["Trade"].ToString();
                                }
                                double NetValue = 0.00;
                                double Trade = 0.00;
                                double salsreturn = 0.00;
                                if (Convert.ToString(DS2.Rows[j]["Trade"]) != "")
                                {
                                    Trade = Convert.ToDouble(DS2.Rows[j]["Trade"]);
                                }
                                if (Convert.ToString(DS2.Rows[j]["SalesReturn"]) != "")
                                {
                                    salsreturn = Convert.ToDouble(DS2.Rows[j]["SalesReturn"]);
                                }
                                NetValue = Convert.ToDouble(DS2.Rows[j]["GrandTotal"]) - Convert.ToDouble(DS2.Rows[j]["PackingAmt"]) - Convert.ToDouble(DS2.Rows[j]["FreeValue"])
                                    - Convert.ToDouble(DS2.Rows[j]["CashDiscount"]) - Convert.ToDouble(DS2.Rows[j]["SplDisc"]) - Convert.ToDouble(DS2.Rows[j]["TaxAmount"])
                                    - salsreturn - Convert.ToDouble(DS2.Rows[j]["ExciseNetValue"]) - Trade;
                                GridTrade[GridTrade.Rows - 1, 15] = NetValue.ToString("F2");
                            }
                        }
                    }
                }
                progressBar1.Value = 180;
                double TotalShare = 0.00;
                for (int j = 1; j < GridTrade.Rows; j++)
                {
                    TotalShare = TotalShare + Convert.ToDouble(GridTrade[j, 12]);
                }
                GridTrade.Rows = GridTrade.Rows + 1;
                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.DarkBlue);
                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.White);
                GridTrade.AutoSizeCols();
                GridTrade[GridTrade.Rows - 1, 0] = "Total";
                GridTrade[GridTrade.Rows - 1, 2] = DS3.Rows[0]["GrandTotal"].ToString();
                GridTrade[GridTrade.Rows - 1, 3] = DS3.Rows[0]["PackingAmt"].ToString();
                GridTrade[GridTrade.Rows - 1, 4] = DS3.Rows[0]["FreeValue"].ToString();
                GridTrade[GridTrade.Rows - 1, 5] = DS3.Rows[0]["CashDiscount"].ToString();
                GridTrade[GridTrade.Rows - 1, 6] = DS3.Rows[0]["SplDisc"].ToString();
                GridTrade[GridTrade.Rows - 1, 7] = DS3.Rows[0]["NetTaxableValue"].ToString();
                GridTrade[GridTrade.Rows - 1, 8] = DS3.Rows[0]["TaxAmount"].ToString();
                GridTrade[GridTrade.Rows - 1, 9] = DS3.Rows[0]["SalesReturn"].ToString();
                GridTrade[GridTrade.Rows - 1, 10] = DS3.Rows[0]["RevFreeAmt"].ToString();
                GridTrade[GridTrade.Rows - 1, 11] = DS3.Rows[0]["CrossValue"].ToString();
                GridTrade[GridTrade.Rows - 1, 12] = Math.Round(TotalShare).ToString()+" "+"%";
                GridTrade[GridTrade.Rows - 1, 13] = DS3.Rows[0]["ExciseNetValue"].ToString();
                GridTrade[GridTrade.Rows - 1, 14] = DS3.Rows[0]["Trade"].ToString();
                double NetValue1 = 0.00;
                NetValue1 = Convert.ToDouble(DS3.Rows[0]["GrandTotal"]) - Convert.ToDouble(DS3.Rows[0]["PackingAmt"]) - Convert.ToDouble(DS3.Rows[0]["FreeValue"])
                    - Convert.ToDouble(DS3.Rows[0]["CashDiscount"]) - Convert.ToDouble(DS3.Rows[0]["SplDisc"]) - Convert.ToDouble(DS3.Rows[0]["TaxAmount"])
                    - Convert.ToDouble(DS3.Rows[0]["SalesReturn"]) - Convert.ToDouble(DS3.Rows[0]["ExciseNetValue"]) - Convert.ToDouble(DS3.Rows[0]["Trade"]);
                GridTrade[GridTrade.Rows - 1, 15] = NetValue1.ToString("F2");

                progressBar1.Value = 200;
            }
            DtAllocate.Rows.Clear();
            DtAllocate1.Rows.Clear();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            DefaultValue();       
            GridTrade.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridTrade.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridTrade.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridTrade.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
           
        }
        private void CmbProduct()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectTurnoverReport("CmbProduct", "", "", "", "",DtAllocate,DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                ChkListCat.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCat.Items.Add(dt45.Rows[i]["SubGroupName"].ToString());
                }
            }
        }

        private void CmbState()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectTurnoverReport("CmbState", "", "", "", "",DtAllocate,DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                ChkListState.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListState.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }

        private void TradeReport_Load(object sender, EventArgs e)
        {
            DefaultValue();        
        }

        private void DefaultValue()
        {
            CmbState();
            CmbProduct();
            for (int i = 0; i < ChkListState.Items.Count; i++)
            {
                ChkListState.SetItemChecked(i, true);
            }
            for (int i = 0; i < ChkListCat.Items.Count; i++)
            {
                ChkListCat.SetItemChecked(i, true);
            }
            radioButton1.Checked = true;
            ChkStateAll.Checked = true;
            ChkCatAll.Checked = true;
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            progressBar1.Visible = false;
        }

        private void ChkStateAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStateAll.Checked == true)
            {
                for (int i = 0; i < ChkListState.Items.Count; i++)
                {
                    ChkListState.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListState.Items.Count; i++)
                {
                    ChkListState.SetItemChecked(i, false);
                }
            }
        }

        private void ChkCatAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCatAll.Checked == true)
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, false);
                }
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            if (DTP6.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (SW.ValidateLeafYear(TxtFrom) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                }
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TurnOverReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void ChkListState_MouseClick(object sender, MouseEventArgs e)
        {
          
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
       
    }
}
