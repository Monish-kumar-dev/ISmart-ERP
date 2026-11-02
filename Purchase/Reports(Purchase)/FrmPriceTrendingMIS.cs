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
    public partial class FrmPriceTrendingMIS : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmPriceTrendingMIS()
        {
            InitializeComponent();
        }

        private void FrmPriceTrendingMIS_Load(object sender, EventArgs e)
        {
            TxtYear.Text = MdlAuto.StrAccYearNew.Substring(0, 4);
            
            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.PriceTrending(0,TxtYear.Text,"","","","MainGroup","");
            ChkListMainGroup.DataSource = Data;
            ChkListMainGroup.DisplayMember = "MainGroupName";
            ChkListMainGroup.ValueMember = "MainGroupCode";

            Data = BL.PriceTrending(0, TxtYear.Text, "", "", "", "Subgroup","");
            ChklistSubgroup.DataSource = Data;
            ChklistSubgroup.DisplayMember = "SubGroupName";
            ChklistSubgroup.ValueMember = "SubGroupCode";
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            TxtYear.Text = MdlAuto.StrAccYearNew.Substring(0, 4);
            c1FlexGridClassic1.Rows = 1;

            System.Data.DataTable Data = new System.Data.DataTable();
            Data = BL.PriceTrending(0, TxtYear.Text, "", "", "", "MainGroup", "");
            ChkListMainGroup.DataSource = Data;
            ChkListMainGroup.DisplayMember = "MainGroupName";
            ChkListMainGroup.ValueMember = "MainGroupCode";

            Data = BL.PriceTrending(0, TxtYear.Text, "", "", "", "Subgroup", "");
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

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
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
    
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                c1FlexGridClassic1.Rows = 16;
                c1FlexGridClassic1.FixedRows = 3;
                c1FlexGridClassic1.FixedCols = 0;
                c1FlexGridClassic1.Cols = 1;
                c1FlexGridClassic1.FixedCols = 1;
                c1FlexGridClassic1.AllowMerging = AllowMergingEnum.RestrictCols;
                c1FlexGridClassic1[0, c1FlexGridClassic1.Cols - 1] = "MONTH";
                c1FlexGridClassic1[1, c1FlexGridClassic1.Cols - 1] = "MONTH";
                c1FlexGridClassic1[2, c1FlexGridClassic1.Cols - 1] = "MONTH";
                c1FlexGridClassic1[3, c1FlexGridClassic1.Cols - 1] = "JAN" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[4, c1FlexGridClassic1.Cols - 1] = "FEB" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[5, c1FlexGridClassic1.Cols - 1] = "MAR" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[6, c1FlexGridClassic1.Cols - 1] = "APR" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[7, c1FlexGridClassic1.Cols - 1] = "MAY" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[8, c1FlexGridClassic1.Cols - 1] = "JUN" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[9, c1FlexGridClassic1.Cols - 1] = "JUL" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[10, c1FlexGridClassic1.Cols - 1] = "AUG" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[11, c1FlexGridClassic1.Cols - 1] = "SEP" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[12, c1FlexGridClassic1.Cols - 1] = "OCT" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[13, c1FlexGridClassic1.Cols - 1] = "NOV" + "" + "-" + TxtYear.Text.Substring(2, 2);
                c1FlexGridClassic1[14, c1FlexGridClassic1.Cols - 1] = "DEC" + "" + "-" + TxtYear.Text.Substring(2, 2);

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
                DT = BL.PriceTrending(0, TxtYear.Text, "", "", "", "Item",XML);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        c1FlexGridClassic1.Cols += 1;
                        c1FlexGridClassic1[0, c1FlexGridClassic1.Cols - 1] = DT.Rows[i]["MainGroupName"].ToString();
                        c1FlexGridClassic1[1, c1FlexGridClassic1.Cols - 1] = DT.Rows[i]["SubGroupName"].ToString();
                        c1FlexGridClassic1[2, c1FlexGridClassic1.Cols - 1] = DT.Rows[i]["ItemCode"].ToString();
                    }
                }
             
                //c1FlexGridClassic1.Cols += 1;
                //c1FlexGridClassic1[0, c1FlexGridClassic1.Cols - 1] = "TOTAL";
                //c1FlexGridClassic1[1, c1FlexGridClassic1.Cols - 1] = "TOTAL";
                //c1FlexGridClassic1[2, c1FlexGridClassic1.Cols - 1] = "TOTAL";
               // c1FlexGridClassic1.set_MergeCol(c1FlexGridClassic1.Cols - 1, true);
                dt = BL.PriceTrending(0, TxtYear.Text, "", "", "", "Data",XML);
                dt1 = BL.PriceTrending(0, TxtYear.Text, "", "", "", "RawMaterial",XML);
               // double dblTotal = 0;
                if (dt.Rows.Count > 0)
                {
                    for (int k = 3; k < c1FlexGridClassic1.Rows - 1; k++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        for (int m = 1; m < c1FlexGridClassic1.Cols; m++)
                        {
                            if (c1FlexGridClassic1[0, m].ToString() != "RAW MATERIAL")
                            {
                                Cursor.Current = Cursors.WaitCursor;
                                var Results = from Row in dt.AsEnumerable()
                                              where
                                              Row.Field<String>("MainGroupName") == Convert.ToString(c1FlexGridClassic1[0, m].ToString())
                                              && Row.Field<String>("SubGroupName") == Convert.ToString(c1FlexGridClassic1[1, m].ToString())
                                               && Row.Field<String>("ItemCode") == Convert.ToString(c1FlexGridClassic1[2, m].ToString())
                                               && Row.Field<String>("Month1") == Convert.ToString(c1FlexGridClassic1[k, 0].ToString())
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    c1FlexGridClassic1[k, m] = Found1.Rows[0]["Rate"].ToString();
                                    //dblTotal = dblTotal + Convert.ToDouble(Found1.Rows[0]["Rate"]);
                                }
                                else
                                {
                                    c1FlexGridClassic1[k, m] = "0.00";
                                }
                            }
                            else
                            {
                                var Results = from Row in dt1.AsEnumerable()
                                              where
                                              Row.Field<String>("Maingroup") == Convert.ToString(c1FlexGridClassic1[0, m].ToString())
                                              && Row.Field<String>("Standard") == Convert.ToString(c1FlexGridClassic1[1, m].ToString())
                                               && Row.Field<String>("standardgrade") == Convert.ToString(c1FlexGridClassic1[2, m].ToString())
                                               && Row.Field<String>("Month1") == Convert.ToString(c1FlexGridClassic1[k, 0].ToString())
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    c1FlexGridClassic1[k, m] = Found1.Rows[0]["Rate"].ToString();
                                    //dblTotal = dblTotal + Convert.ToDouble(Found1.Rows[0]["Rate"]);
                                }
                                else
                                {
                                    c1FlexGridClassic1[k, m] = "0.00";
                                }
                            }
                        }
                       // c1FlexGridClassic1[k, c1FlexGridClassic1.Cols - 1] = Math.Round(dblTotal, 2);

                    }
                }
                //c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = "TOTAL";
                //for (int i = 1; i < c1FlexGridClassic1.Cols; i++)
                //{
                //    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, i] = c1FlexGridClassic1.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, c1FlexGridClassic1.Rows - 2, i);
                //}
                //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.LightGray);
                //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, Color.LightGray);
                //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, c1FlexGridClassic1.Rows - 1, 0, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                //c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, c1FlexGridClassic1.Cols - 1, c1FlexGridClassic1.Rows - 1, c1FlexGridClassic1.Cols - 1, true);
                Cursor.Current = Cursors.WaitCursor;
                c1FlexGridClassic1.set_MergeRow(0, true);
                c1FlexGridClassic1.set_MergeRow(1, true);
                c1FlexGridClassic1.set_MergeRow(2, true);
                c1FlexGridClassic1.set_MergeCol(0, true);
                c1FlexGridClassic1.set_MergeCol(c1FlexGridClassic1.Cols - 1, true);
                c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, c1FlexGridClassic1.Cols - 1, TextAlignEnum.CenterCenter);
                c1FlexGridClassic1.AutoSizeCols();
                c1FlexGridClassic1.AllowSorting = AllowSortingEnum.None;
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
    }
}
