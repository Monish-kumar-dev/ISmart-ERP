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
    public partial class FrmBudgetDetailReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        public FrmBudgetDetailReport()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            DataTable dt4 = new DataTable();
            DataTable dt5 = new DataTable();
            DataTable dt6 = new DataTable();
            int open, usedS, usedE, BalS, BalE;
            dt = BL.SelectLeaveBalanceReport(CmbMonth.Text, TxtYear.Text, "MonthName");
            dt3 = BL.SelectLeaveBalanceReport(CmbMonth.Text, TxtYear.Text, "AccHead");
            //dt1 = BL.SelectLeaveBalanceReport(CmbMonth.Text, TxtYear.Text, "Second");
            dt2 = BL.SelectLeaveBalanceReport(CmbMonth.Text, TxtYear.Text, "AccDetails");
            //dt3 = BL.SelectLeaveBalanceReport(CmbMonth.Text, TxtYear.Text, "Employee");
            GrdRejection.Rows = 3;
            GrdRejection.FixedRows = 0;           
            GrdRejection.Cols = 4;
            GrdRejection.FrozenCols = 4;
            GrdRejection[0, 0] = MdlAuto.CompanyName;
            GrdRejection[1, 0] = "SL No";
            GrdRejection[2, 0] = "SL No";
            GrdRejection.set_ColWidth(0, 40);
            GrdRejection[0, 1] = MdlAuto.CompanyName;
            GrdRejection[1, 1] = "Department Code";
            GrdRejection[2, 1] = "Department Code";
            GrdRejection.set_ColWidth(1, 75);
            GrdRejection[0, 2] = MdlAuto.CompanyName;
            GrdRejection[1, 2] = "Account Code";
            GrdRejection[2, 2] = "Account Code";
            GrdRejection.set_ColWidth(2, 180);
            GrdRejection[0, 3] = MdlAuto.CompanyName;
            GrdRejection[1, 3] = "Account Name";
            GrdRejection[2, 3] = "Account Name";
            GrdRejection.set_ColWidth(3, 200);
            GrdRejection.set_RowHeight(2, 50);
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    GrdRejection.Cols = GrdRejection.Cols + 1;
                    GrdRejection[0, GrdRejection.Cols - 1] = MdlAuto.CompanyName;
                    GrdRejection[1, GrdRejection.Cols - 1] = dt.Rows[j]["ShortName"].ToString();
                    GrdRejection[2, GrdRejection.Cols - 1] = "Opening";
                    GrdRejection.set_ColWidth(GrdRejection.Cols - 1, 75);
                    GrdRejection.Cols = GrdRejection.Cols + 1;
                    GrdRejection[0, GrdRejection.Cols - 1] = MdlAuto.CompanyName;
                    GrdRejection[1, GrdRejection.Cols - 1] = dt.Rows[j]["ShortName"].ToString();
                    GrdRejection[2, GrdRejection.Cols - 1] = "Budget";
                    GrdRejection.set_ColWidth(GrdRejection.Cols - 1, 75);
                    GrdRejection.Cols = GrdRejection.Cols + 1;
                    GrdRejection[0, GrdRejection.Cols - 1] = MdlAuto.CompanyName;
                    GrdRejection[1, GrdRejection.Cols - 1] = dt.Rows[j]["ShortName"].ToString();
                    GrdRejection[2, GrdRejection.Cols - 1] = "Utilize";
                    GrdRejection.set_ColWidth(GrdRejection.Cols - 1, 75);
                    GrdRejection.Cols = GrdRejection.Cols + 1;
                    GrdRejection[0, GrdRejection.Cols - 1] = MdlAuto.CompanyName;
                    GrdRejection[1, GrdRejection.Cols - 1] = dt.Rows[j]["ShortName"].ToString();
                    GrdRejection[2, GrdRejection.Cols - 1] = "Consumed";
                    GrdRejection.set_ColWidth(GrdRejection.Cols - 1, 75);
                    GrdRejection.Cols = GrdRejection.Cols + 1;
                    GrdRejection[0, GrdRejection.Cols - 1] = MdlAuto.CompanyName;
                    GrdRejection[1, GrdRejection.Cols - 1] = dt.Rows[j]["ShortName"].ToString();
                    GrdRejection[2, GrdRejection.Cols - 1] = "Pending";
                    GrdRejection.set_ColWidth(GrdRejection.Cols - 1, 75);
                }
            }
            open = GrdRejection.Cols - 1;

            if (dt3.Rows.Count > 0)
            {
                for (int i = 0; i < dt3.Rows.Count; i++)
                {
                    GrdRejection.Rows = GrdRejection.Rows + 1;
                    GrdRejection[GrdRejection.Rows - 1, 0] = i + 1;
                    GrdRejection[GrdRejection.Rows - 1, 1] = dt3.Rows[i]["CostCenterCode"].ToString();
                    GrdRejection[GrdRejection.Rows - 1, 2] = dt3.Rows[i]["AccCode"].ToString();
                    GrdRejection[GrdRejection.Rows - 1, 3] = dt3.Rows[i]["AccName"].ToString();
                    if (dt2.Rows.Count > 0)
                    {
                        for (int l = 4; l < GrdRejection.Cols; l++)
                        {
                            var Results31 = from row in dt2.AsEnumerable()
                                            where ((row.Field<string>("AccCode") == Convert.ToString(GrdRejection[GrdRejection.Rows - 1, 2])) && (row.Field<string>("Pmonth") == Convert.ToString(GrdRejection[1, l])) && (row.Field<string>("pType") == Convert.ToString(GrdRejection[2, l])))
                                            select row;
                            DataTable Found31 = new DataTable();
                            if (Results31.Any())
                            {
                                Found31 = Results31.CopyToDataTable();
                            }
                            if (Found31.Rows.Count > 0)
                            {
                                GrdRejection[GrdRejection.Rows - 1, l] = Found31.Rows[0]["Amount"].ToString();

                            }
                            else
                            {
                                if (l > 4)
                                {
                                    if (Convert.ToString(GrdRejection[2, l]) == "Opening")
                                    {
                                        GrdRejection[GrdRejection.Rows - 1, l] = GrdRejection[GrdRejection.Rows - 1, l - 1];
                                    }
                                }
                            }

                        }
                    }
                   
                }
            }


            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 2, GrdRejection.Cols - 1, Color.LightBlue);

            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 4, GrdRejection.Rows - 1, 8, Color.LightCyan );
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 9, GrdRejection.Rows - 1, 13, Color.LightPink);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 14, GrdRejection.Rows - 1, 18, Color.LightGreen);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 19, GrdRejection.Rows - 1, 23, Color.LightYellow);

            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 24, GrdRejection.Rows - 1, 28, Color.LightCyan);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 29, GrdRejection.Rows - 1, 33, Color.LightPink);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 34, GrdRejection.Rows - 1, 38, Color.LightGreen);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 39, GrdRejection.Rows - 1, 43, Color.LightYellow);


            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 44, GrdRejection.Rows - 1, 48, Color.LightCyan);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 49, GrdRejection.Rows - 1, 53, Color.LightPink);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 54, GrdRejection.Rows - 1, 58, Color.LightGreen);
            GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 59, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.LightYellow);

            //GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 4, GrdRejection.Rows - 1, open, Color.LightPink);
            ////GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, usedS, GrdRejection.Rows - 1, usedE, Color.LightGreen);
            ////GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, BalS, GrdRejection.Rows - 1, BalE, Color.LightCyan);


            //GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdRejection.Cols - 3, GrdRejection.Rows - 1, GrdRejection.Cols - 2, Color.LightBlue);
            //GrdRejection.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdRejection.Cols - 1, GrdRejection.Rows - 1, GrdRejection.Cols - 1, Color.LightCoral);
           
            GrdRejection.set_MergeRow(0, true);
            GrdRejection.set_MergeRow(1, true);
            GrdRejection.set_MergeRow(2, true);
            GrdRejection.set_MergeCol(0, true);
            GrdRejection.set_MergeCol(1, true);
            GrdRejection.set_MergeCol(2, true);
            GrdRejection.set_MergeCol(3, true);
             
            GrdRejection.set_MergeCol(GrdRejection.Cols - 3, true);
            GrdRejection.set_MergeCol(GrdRejection.Cols - 2, true);
            GrdRejection.set_MergeCol(GrdRejection.Cols - 1, true);
            GrdRejection.AllowMerging = AllowMergingEnum.Free;
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GrdRejection.Rows = 3;
            TxtYear.Clear();
            CmbMonth.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRejection.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void btnPrint_Click(object sender, EventArgs e)
        {

            PrintDocument pd = GrdRejection.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdRejection.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

      
    }
}
