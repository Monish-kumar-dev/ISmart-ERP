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
    public partial class TradeReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();      
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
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
        public TradeReport()
        {
            InitializeComponent();
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DtDatas = new DataTable();
            DRows = null;
            DtAllocate = new DataTable();
            DtDatas.Columns.Add(new DataColumn("SubGroupName", typeof(String)));

            for (int i = 0; i < ChkListCat.Items.Count; i++)
            {
                if (ChkListCat.GetItemChecked(i))
                {
                    string str = (string)ChkListCat.Items[i];
                    DRows = DtDatas.NewRow();
                    DRows["SubGroupName"] = str;
                    DtDatas.Rows.Add(DRows);
                    DtAllocate = DtDatas;
                }
                else
                {
                    string str = (string)ChkListCat.Items[i];
                }
            }
            LoadReport();
            //Subtotal();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            state.SelectedIndex = 0;
            GridTrade.Rows = 0;
            GridTrade.Rows = 1;
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
          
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
            dt45 = BL.SelectTradeReport("", "CmbProduct", "", "", "", DtAllocatetmp);
            if (dt45.Rows.Count > 0)
            {
                ChkListCat.Items.Clear();
               
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCat.Items.Add(dt45.Rows[i]["SubGroupName"].ToString());
                }
                //ChkListCat.SelectedIndex = 0;
            }
        }

        private void CmbState()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectTradeReport("", "CmbState", "", "", "", DtAllocatetmp);
            if (dt45.Rows.Count > 0)
            {
                state.Items.Clear();
                state.Items.Add("SELECT");
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    state.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
                state.SelectedIndex = 0;
            }
        }

        private void TradeReport_Load(object sender, EventArgs e)
        {           
            CmbState();
            CmbProduct();
            state.SelectedIndex = 0;
            CmbExport.SelectedIndex = 0;
            CmbExport.Enabled = false;
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            ChkCat.Checked = true;
        }


        public void LoadReport()
        {
            try
            {

                

                if (state.Text != "SELECT")
                {
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    DataTable dtLoad = new DataTable();
                    dt = BL.SelectTradeReport(state.Text, "BtnProcess2", TxtFromDate.Text, TxtToDate.Text, "", DtAllocate);
                    dtL1 = BL.SelectTradeReport(state.Text, "BtnProcess3", TxtFromDate.Text, TxtToDate.Text, "", DtAllocatetmp);
                    dtLoad = BL.SelectTradeReport("", "SelectARD", "", "", "", DtAllocatetmp);
              
                    int rowcount = dtLoad.Rows.Count;
                    GridTrade.Cols = rowcount + rowcount + 16;
                    GridTrade.Rows = 1;
                    if (dt.Rows.Count > 0)
                    {
                        GridTrade.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GridTrade.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GridTrade.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GridTrade.AllowMerging = AllowMergingEnum.RestrictCols;
                        GridTrade.AllowDragging = AllowDraggingEnum.Columns;
                        GridTrade.AllowFreezing = AllowFreezingEnum.Both;
                        GridTrade.AutoSizeCols();
                        GridTrade[0, 0] = "Catergory";
                        GridTrade[0, 1] = "Invoice No";
                        GridTrade[0, 2] = "Item Code";
                        GridTrade[0, 3] = "Item Name";
                        GridTrade[0, 4] = "Qty";
                        GridTrade[0, 5] = "Value";
                        GridTrade[0, 6] = "Total Amount";
                        GridTrade[0, 7] = "Tax Amount";
                        GridTrade[0, 8] = "Scheme Amount";
                        GridTrade[0, 9] = "Cash Discount";
                        GridTrade[0, 10] = "Special Discount 1";
                        GridTrade[0, 11] = "Special Discount 2";
                        GridTrade[0, 12] = "SchemeQty";
                        GridTrade[0, 13] = "Effective Qty Incentive";
                    
                        if (dtLoad.Rows.Count > 0)
                        {
                            int r = 14;
                            for (int i = 0; i < dtLoad.Rows.Count; i++)
                            {
                                GridTrade[0, r] = dtLoad.Rows[i]["IncentiveName"].ToString();
                                //GridTrade.set_ColWidth(r, 150);
                                GridTrade.AutoSizeCols();
                                r = r + 1;
                            }
                        }
                        if (dtLoad.Rows.Count > 0)
                        {
                            int q = dtLoad.Rows.Count + 14;
                            for (int i = 0; i < dtLoad.Rows.Count; i++)
                            {
                                GridTrade[0, q] = dtLoad.Rows[i]["IncentiveName"].ToString() + "" + "Amount";
                               // GridTrade.set_ColWidth(q, 150);
                                GridTrade.AutoSizeCols();
                                q = q + 1;
                            }
                        }
                        System.Globalization.CultureInfo language = new System.Globalization.CultureInfo("hi-IN");
                        InputLanguage.CurrentInputLanguage = InputLanguage.FromCulture(language);
                        // Set the Format of the respective Column to Currency
                        GridTrade.AllowDragging = AllowDraggingEnum.Columns;
                        int Add = rowcount + rowcount + 14;
                        //   GridTrade.Cols = GridTrade.Cols + 1;
                        GridTrade[0, Add] = "Total Incentive";
                        GridTrade.set_ColFormat(Add , "N2");
                        GridTrade.set_ColWidth(Add, 150);
                        GridTrade[0, Add + 1] = "NNSP Value";
                         GridTrade.set_ColFormat(Add + 1, "N2");
                        
                        GridTrade.set_ColWidth(Add + 1, 150);

                        GridTrade.OutlineCol = 0;
                        GridTrade.set_ColWidth(0, 150);
                        GridTrade.set_ColWidth(1, 200);
                        GridTrade.set_ColWidth(2, 150);
                        GridTrade.set_ColWidth(3, 250);
                        GridTrade.set_ColWidth(4, 150);
                        GridTrade.set_ColWidth(5, 150);
                        GridTrade.set_ColWidth(6, 150);
                        GridTrade.set_ColWidth(7, 150);
                        GridTrade.set_ColWidth(8, 150);
                        GridTrade.set_ColWidth(9, 150);
                        GridTrade.set_ColWidth(10, 150);
                        GridTrade.set_ColWidth(11, 150);
                        GridTrade.set_ColWidth(12, 150);
                        GridTrade.set_ColWidth(13, 150);
                   

                        //*** Level One ***//
                        int j = 0;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            GridTrade.Rows = GridTrade.Rows + 1;
                            GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                            GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                            GridTrade[GridTrade.Rows - 1, 0] = dt.Rows[i]["SubGroupName"].ToString();
                            GridTrade[GridTrade.Rows - 1, 4] = dt.Rows[i]["Quantity"].ToString();
                            GridTrade[GridTrade.Rows - 1, 5] = dt.Rows[i]["Value"].ToString();
                            GridTrade[GridTrade.Rows - 1, 6] = dt.Rows[i]["TotalAmount"].ToString();
                            GridTrade[GridTrade.Rows - 1, 7] = dt.Rows[i]["TaxAmount"].ToString();
                            GridTrade[GridTrade.Rows - 1, 8] = dt.Rows[i]["SchemeAmt"].ToString();
                            GridTrade[GridTrade.Rows - 1, 9] = dt.Rows[i]["CashDiscount"].ToString();
                            GridTrade[GridTrade.Rows - 1, 10] = dt.Rows[i]["SpClDisAmt1"].ToString();
                            GridTrade[GridTrade.Rows - 1, 11] = dt.Rows[i]["SpClDisAmt2"].ToString();
                            GridTrade[GridTrade.Rows - 1, 12] = dt.Rows[i]["SchemeQty"].ToString();
                            GridTrade[GridTrade.Rows - 1, 13] = dt.Rows[i]["EffectiveQty"].ToString();
                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.LightCoral);
                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.Black);
                            if (dtL1.Rows.Count > 0)
                            {
                                Double Value = 0.00, Value1 = 0.00, Value2 = 0.00, Value3 = 0.00;
                                int Count = 0;
                                for (int k = 0; k < dtL1.Rows.Count; k++)
                                {
                                    if (dt.Rows[i]["SubGroupCode"].ToString() == dtL1.Rows[k]["SubGroup"].ToString())
                                    {
                                        GridTrade.Rows = GridTrade.Rows + 1;
                                        GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                        if (Convert.ToString(dtL1.Rows[k]["Type"]) != "Invoice")
                                        {
                                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.LightPink);
                                        }
                                        GridTrade[GridTrade.Rows - 1, 1] = dtL1.Rows[k]["InvoiceNo"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 2] = dtL1.Rows[k]["ProductCode"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 3] = dtL1.Rows[k]["ItemName"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 4] = dtL1.Rows[k]["Quantity"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 5] = dtL1.Rows[k]["Value"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 6] = dtL1.Rows[k]["TotalAmount"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 7] = dtL1.Rows[k]["TaxAmount"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 8] = dtL1.Rows[k]["SchemeAmt"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 9] = dtL1.Rows[k]["CashDiscount"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 10] = dtL1.Rows[k]["SpClDisAmt1"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 11] = dtL1.Rows[k]["SpClDisAmt2"].ToString();
                                        GridTrade[GridTrade.Rows - 1, 12] = dtL1.Rows[k]["SchemeQty"].ToString();
                                        double sd = 0.00;
                                        sd = Convert.ToDouble(dtL1.Rows[k]["EQty"].ToString());

                                        GridTrade[GridTrade.Rows - 1, 13] = sd.ToString();
                                        double sd1 = 0.00;
                                        if (sd != 0.0)
                                        {
                                             sd1 = (Convert.ToDouble(dtL1.Rows[k]["Value"].ToString()) / sd);
                                        }
                                        else
                                        {
                                             sd1 = 0.00;
                                        }
                                        int x = 0, m = 13;
                                        double AA;
                                        for (int n = 0; n < dtLoad.Rows.Count; n++)
                                        {
                                            if (m < GridTrade.Cols)
                                            {
                                                if (Convert.ToString(dtL1.Rows[k]["Rate" + x + ""]) != "0.00")
                                                {
                                                    GridTrade[GridTrade.Rows - 1, m + 1] = dtL1.Rows[k]["Rate" + x + ""].ToString();
                                                  
                                                }
                                                else
                                                {
                                                    if (Convert.ToString(dtL1.Rows[k]["Disc" + x + ""]) != "0.00")
                                                    {
                                                        double Dis = Convert.ToDouble(dtL1.Rows[k]["Disc" + x + ""].ToString());
                                                        double DisAmt = (Math.Round(sd1, 2) * Math.Round(Dis, 2)) / 100;
                                                        GridTrade[GridTrade.Rows - 1, m + 1] = SW.STRndFormatNo(DisAmt, 2);
                                                       
                                                    }
                                                    else
                                                    {
                                                        GridTrade[GridTrade.Rows - 1, m + 1] = "0.00";
                                                    }
                                                }

                                                x++;
                                            }
                                            
                                         
                                            m = m + 1;
                                        }
                                        int y = 0, w = dtLoad.Rows.Count + 13;
                                        double TotalShare = 0.00;

                                        for (int n = 0; n < dtLoad.Rows.Count; n++)
                                        {

                                            if (w < GridTrade.Cols)
                                            {
                                                if (Convert.ToString(dtL1.Rows[k]["Rate" + y + ""]) != "0.00")
                                                {
                                                    double aa = Convert.ToDouble(dtL1.Rows[k]["Rate" + y + ""].ToString());
                                                    double dd = Math.Round(aa,2) * Math.Round(sd,2);
                                                    GridTrade[GridTrade.Rows - 1, w + 1] = SW.STRndFormatNo(dd, 2);
                                                }
                                                else
                                                {
                                                    if (Convert.ToString(dtL1.Rows[k]["Disc" + y + ""]) != "0.00")
                                                    {
                                                        double aa = Convert.ToDouble(dtL1.Rows[k]["Disc" + y + ""].ToString());
                                                        double dd = (Math.Round(aa,2) * Math.Round(sd1,2)) / 100 * Math.Round(sd,2);
                                                        GridTrade[GridTrade.Rows - 1, w + 1] = Math.Round(dd, 2);
                                                    }
                                                    else
                                                    {
                                                        GridTrade[GridTrade.Rows - 1, w + 1] = "0.00";
                                                    }
                                                }
                                                y++;
                                            }

                                            TotalShare = TotalShare + Convert.ToDouble(GridTrade[GridTrade.Rows - 1, w + 1]);
                                            w = w + 1;
                                            int CurRow = GridTrade.Row;
                                            GridTrade[GridTrade.Rows - 1, Add] = SW.STRndFormatNo(TotalShare,2);
                                        }

                                        Double Inv = Convert.ToDouble(dtL1.Rows[k]["Value"].ToString());
                                        Double Sch = Convert.ToDouble(dtL1.Rows[k]["SchemeAmt"].ToString());
                                        Double Cash = Convert.ToDouble(dtL1.Rows[k]["CashDiscount"].ToString());
                                        Double Spl1 = Convert.ToDouble(dtL1.Rows[k]["SpClDisAmt1"].ToString());
                                        Double Spl2 = Convert.ToDouble(dtL1.Rows[k]["SpClDisAmt2"].ToString());
                                        Double NSP = Inv - TotalShare - Sch - Cash - Spl1 - Spl2;
                                        GridTrade[GridTrade.Rows - 1, Add + 1] = SW.STRndFormatNo(NSP,2);
                                        Value = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, Add]);
                                        Value1 = SW.STRndFormatNo(Value1,2) + SW.STRndFormatNo(Value,2);
                                        Value2 = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, Add + 1]);
                                        Value3 = SW.STRndFormatNo(Value3, 2) + SW.STRndFormatNo(Value2, 2);
                                        Count = Count + 1;
                                    }
                                    GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                                    GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.DarkBlue);
                                    //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                                }
                                GridTrade[GridTrade.Rows - Count - 1, Add] = SW.STRndFormatNo(Value1, 2);
                                string ddd = Value1.ToString();
                                GridTrade[GridTrade.Rows - Count - 1, Add + 1] = SW.STRndFormatNo(Value3, 2);
                            }
                        }
                        j++;
                    }
                    else
                    {
                        MessageBox.Show("No Data in Selected State", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        state.SelectedIndex = 0;
                        state.Focus();
                    }
                    for (int i = 1; i < GridTrade.Rows - 1; i++)
                    {
                        if (GridTrade.get_IsSubtotal(i) != true)
                        {
                            GridTrade.set_IsCollapsed(i, true);
                        }
                    }
                 
                }
                else
                {
                    MessageBox.Show("Select The State", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    state.Focus();
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtFromDate.Text != "")
            {
                if (TxtToDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                    {
                        TxtFromDate.Text = "";
                        TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "")
            {
                if (TxtFromDate.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                    {
                        TxtToDate.Text = "";
                        TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFromDate, TxtToDate);
        }

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFromDate, TxtToDate);
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDate(TxtFromDate, TxtToDate);
        }

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFromDate, TxtToDate);
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "")
            {
                if (SW.ValidateLeafYear(TxtToDate) == false)
                {
                    SW.CheckDate(TxtFromDate, TxtToDate);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDate(TxtFromDate, TxtToDate);
        }

        private void ChkListCat_Leave(object sender, EventArgs e)
        {
           
        }

        private void ChkListCat_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            
        }

        private void TradeReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCat.Checked == true)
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

        private void state_SelectedIndexChanged(object sender, EventArgs e)
        {
           
            GridTrade.Rows = 0;
            GridTrade.Rows = 1;
          
        }

        private void GridTrade_Click(object sender, EventArgs e)
        {

        }

   

       
    }
}
