using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmMonthlyPurchaseSummary : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmMonthlyPurchaseSummary()
        {
            InitializeComponent();
        }

        private void FrmMonthlyPurchaseSummary_Load(object sender, EventArgs e)
        {
            CmbMonth.Text = DateTime.Now.ToString("MMM").ToUpper();
            TxtYear.Text = MdlAuto.StrAccYearNew.Substring(0, 4);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            TxtYear.Text = MdlAuto.StrAccYearNew.Substring(0, 4);
            CmbMonth.Text = DateTime.Now.ToString("MMM").ToUpper();
            c1FlexGridClassic1.DataSource = null;
            c1FlexGridClassic1.Rows = 1;
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGridClassic1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGridClassic1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGridClassic1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            try
            {
                Process();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
                Cursor.Current = Cursors.Default;
            }

        }
        private void Process()
        {
            c1FlexGridClassic1.DataSource = null;
            DataTable DT = new DataTable();
            if (CmbMonth.Text != "")
            {
                DT = BL.PurchaseMonthly(CmbMonth.SelectedIndex + 1, TxtYear.Text, "",MdlAuto.StrAccYearNew, "", "DATA");
            }
            else
            {
                MessageBox.Show("Month Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            c1FlexGridClassic1[0, 0] = "SL.No";
            Cursor.Current = Cursors.WaitCursor;
            if (DT.Rows.Count > 0)
            {
                c1FlexGridClassic1.DataSource = DT;
                Cursor.Current = Cursors.Default;
            }
            else
            {
                MessageBox.Show("No Records Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            c1FlexGridClassic1.AutoSizeCols();
            SW.SWRowHeaderNocomp(c1FlexGridClassic1);
            c1FlexGridClassic1.AllowEditing = false;
            c1FlexGridClassic1.AllowSorting = AllowSortingEnum.None;
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.Pink);
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = MdlAuto.StrAccYearNew.Substring(0, 4);
        }

        private void c1FlexGridClassic1_KeyDown(object sender, KeyEventArgs e)
        {
            if (c1FlexGridClassic1.RowSel > 0)
            {
                int row = c1FlexGridClassic1.Row;
                int LastRow = c1FlexGridClassic1.Rows - 1;
                if (e.KeyCode == Keys.Enter)
                {
                    if (c1FlexGridClassic1.ColSel == 3)
                    {
                        if (LastRow != row)
                        {
                            String Category = c1FlexGridClassic1[row, 1].ToString();
                            dt = BL.PurchaseMonthly(CmbMonth.SelectedIndex + 1, TxtYear.Text, Category,MdlAuto.StrAccYearNew, "", "POValue");
                            c1FlexGridClassic1.DataSource = null;
                            if (dt.Rows.Count > 0)
                            {
                                Cursor.Current = Cursors.WaitCursor;
                                c1FlexGridClassic1.DataSource = dt;
                                Cursor.Current = Cursors.Default;
                            }
                            c1FlexGridClassic1[0, 0] = "SL.No";
                            c1FlexGridClassic1.AutoSizeCols();
                            SW.SWRowHeaderNocomp(c1FlexGridClassic1);
                        }
                    }
                    if (c1FlexGridClassic1.ColSel == 2)
                    {
                        if (LastRow != row)
                        {
                            String Category = c1FlexGridClassic1[row, 1].ToString();
                            dt = BL.PurchaseMonthly(CmbMonth.SelectedIndex + 1, TxtYear.Text, Category, MdlAuto.StrAccYearNew, "", "POPendingValue");
                            c1FlexGridClassic1.DataSource = null;
                            if (dt.Rows.Count > 0)
                            {
                                Cursor.Current = Cursors.WaitCursor;
                                c1FlexGridClassic1.DataSource = dt;
                                Cursor.Current = Cursors.Default;
                            }
                            c1FlexGridClassic1[0, 0] = "SL.No";
                            c1FlexGridClassic1.AutoSizeCols();
                            SW.SWRowHeaderNocomp(c1FlexGridClassic1);
                        }
                    }
                    if (c1FlexGridClassic1.ColSel == 5)
                    {
                        String Category = c1FlexGridClassic1[row, 1].ToString();
                        if (Category != "TOTAL")
                        {
                            dt = BL.PurchaseMonthly(CmbMonth.SelectedIndex + 1, TxtYear.Text, Category, MdlAuto.StrAccYearNew, "", "GRNValue");
                            c1FlexGridClassic1.DataSource = null;
                            if (dt.Rows.Count > 0)
                            {
                                Cursor.Current = Cursors.WaitCursor;
                                c1FlexGridClassic1.DataSource = dt;
                            }
                            c1FlexGridClassic1[0, 0] = "SL.No";
                            c1FlexGridClassic1.AutoSizeCols();
                            SW.SWRowHeaderNocomp(c1FlexGridClassic1);
                        }
                    }
                    c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                    c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.Pink);
                }
                if (e.KeyCode == Keys.Back)
                {
                    Process();
                }
            }

        }

        private void BtnSchOk_Click(object sender, EventArgs e)
        {
          
        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {
       
        }
    }
}
