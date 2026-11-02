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
    public partial class FrmCategoryScrapSummaryMIS : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmCategoryScrapSummaryMIS()
        {
            InitializeComponent();
        }

        private void FrmScrapSummaryMIS_Load(object sender, EventArgs e)
        {
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
        }
        private void BtnShow_Click(object sender, EventArgs e)
        {
            Process();
        }
        private void Process()
        {
            c1FlexGridClassic1.DataSource = null;
            DateTime monthStartDate = new DateTime(DateTime.Now.Year, CmbMonth.SelectedIndex + 1, 1);
            int daysInMonth = DateTime.DaysInMonth(DateTime.Now.Year, CmbMonth.SelectedIndex + 1);
            DateTime monthEndDate = new DateTime(DateTime.Now.Year, CmbMonth.SelectedIndex + 1, daysInMonth);
            DataTable dt = new DataTable();
            dt = BL.SelectMISScrapCategory(monthStartDate.ToString(), monthEndDate.ToString(), "Data", "");
            if (dt.Rows.Count > 0)
            {
                c1FlexGridClassic1.DataSource = dt;
                c1FlexGridClassic1[0, 0] = "SL.No";
                SW.SWRowHeaderNocomp(c1FlexGridClassic1);
                c1FlexGridClassic1.AutoSizeCols();
                c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.GreenYellow);
                c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.GreenYellow);
            }
            else
            {
                MessageBox.Show("No Records Found", SW.strCompanyName);
            }

        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            c1FlexGridClassic1.DataSource = null;
            c1FlexGridClassic1.Rows = 1;
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGridClassic1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
                PrintGridFlags.FitToPage);
        }

        private void c1FlexGridClassic1_KeyDown(object sender, KeyEventArgs e)
        {
            if (c1FlexGridClassic1.RowSel > 0)
            {
                int row = c1FlexGridClassic1.Row;
                int cols = c1FlexGridClassic1.Col;
                int LastRow = c1FlexGridClassic1.Rows - 1;
                int LastCol = c1FlexGridClassic1.Cols - 1;
                if (e.KeyCode == Keys.Enter)
                {
                    if (cols > 1)
                    {
                        if (c1FlexGridClassic1.ColSel == cols)
                        {
                            if (LastRow != row)
                            {
                                if (LastCol != cols)
                                {
                                    String Category = c1FlexGridClassic1[row, 1].ToString();
                                    String Date = c1FlexGridClassic1[0, cols].ToString();
                                    c1FlexGridClassic1.DataSource = null;
                                    DateTime monthStartDate = new DateTime(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex + 1, Convert.ToInt32(Date));
                                    int daysInMonth = DateTime.DaysInMonth(DateTime.Now.Year, CmbMonth.SelectedIndex + 1);
                                    DateTime monthEndDate = new DateTime(DateTime.Now.Year, CmbMonth.SelectedIndex + 1, daysInMonth);
                                    DataTable dt = new DataTable();
                                    dt = BL.SelectMISScrapCategory(monthStartDate.ToString(), monthEndDate.ToString(), "DaywiseData", Category);
                                    if (dt.Rows.Count > 0)
                                    {
                                        c1FlexGridClassic1.DataSource = dt;
                                        c1FlexGridClassic1[0, 0] = "SL.No";
                                        SW.SWRowHeaderNocomp(c1FlexGridClassic1);
                                        c1FlexGridClassic1.AutoSizeCols();
                                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.GreenYellow);
                                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                                        c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.GreenYellow);
                                    }
                                    else
                                    {
                                        MessageBox.Show("No Records Found", SW.strCompanyName);
                                    }
                                }
                            }
                        }
                    }
                }
                if (e.KeyCode == Keys.Back)
                {
                    Process();
                }
            }
        }
    }
}
