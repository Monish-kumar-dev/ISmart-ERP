using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmConsolidatedARDStock : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;        
        SqlConnection con;

        public frmConsolidatedARDStock()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            lpLoadStock();
        }

        private void lpLoadStock()
        {
            try
            {
                this.Cursor = Cursors.WaitCursor;
                string strFinStDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(0, 4) + "-04-01";
                string strFinEnDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4) + "-03-31";
                int liDateDiff;
                double ldblSubTotal = 0;
                con = SW.SwotConnection();
                con.Open();
                DataSet ds = new DataSet();
                ds = BL.SelectConsolidatedARDStock(strFinStDate, DtpToDate.Value.ToString("yyyy-MM-dd"), DateTime.Now.ToString("yyyy-MM-dd"));
                if (ds.Tables[0].Rows.Count > 0)
                {
                    FlexStkDet.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexStkDet.Rows = 4;
                    FlexStkDet.FixedRows = 4;
                    FlexStkDet.Cols = 5;
                    FlexStkDet.WordWrap = true;
                    

                    FlexStkDet[1, 0] = "ARD CODE";
                    FlexStkDet[1, 1] = "ARD NAME";
                    FlexStkDet[1, 2] = "CITY";
                    FlexStkDet[1, 3] = "STATE";
                    FlexStkDet[1, 4] = "LAST TRANS. DATE";

                    FlexStkDet[2, 0] = "ARD CODE";
                    FlexStkDet[2, 1] = "ARD NAME";
                    FlexStkDet[2, 2] = "CITY";
                    FlexStkDet[2, 3] = "STATE";
                    FlexStkDet[2, 4] = "LAST TRANS. DATE";

                    FlexStkDet[3, 0] = "ARD CODE";
                    FlexStkDet[3, 1] = "ARD NAME";
                    FlexStkDet[3, 2] = "CITY";
                    FlexStkDet[3, 3] = "STATE";
                    FlexStkDet[3, 4] = "LAST TRANS. DATE";

                    FlexStkDet.set_ColWidth(0, 50);
                    FlexStkDet.set_ColWidth(1, 150);
                    FlexStkDet.set_ColWidth(2, 75);
                    FlexStkDet.set_ColWidth(3, 75);
                    FlexStkDet.set_ColWidth(4, 75);
                    FlexStkDet.set_RowHeight(2, 35);
                    FlexStkDet.set_RowHeight(3, 65);
                    //FlexStkDet.set_RowHidden(1, true);
                    //FlexStkDet.AutoSizeRows();
                    for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    {
                        FlexStkDet.Rows += 1;
                        FlexStkDet[FlexStkDet.Rows - 1, 0] = ds.Tables[0].Rows[i]["ARDCode"];
                        FlexStkDet[FlexStkDet.Rows - 1, 1] = ds.Tables[0].Rows[i]["ARDName"];
                        FlexStkDet[FlexStkDet.Rows - 1, 2] = ds.Tables[0].Rows[i]["City"];
                        FlexStkDet[FlexStkDet.Rows - 1, 3] = ds.Tables[0].Rows[i]["State"];
                    }

                    for (int i = 0; i < ds.Tables[1].Rows.Count; i++)
                    {
                        for (int j = 4; j < FlexStkDet.Rows; j++)
                        {
                            if (Convert.ToString( ds.Tables[1].Rows[i]["ARDCode"]).Trim() == Convert.ToString(FlexStkDet[j, 0]).Trim())
                            {
                                FlexStkDet[j, 4] = Convert.ToDateTime(ds.Tables[1].Rows[i]["LastTransDate"]).ToString("dd-MM-yyyy");
                                if (Convert.ToInt32(ds.Tables[1].Rows[i]["DiffDays"]) > 5)
                                {
                                    FlexStkDet.Row = j;
                                    FlexStkDet.Col = 4;
                                    FlexStkDet.CellForeColor = Color.Red;
                                }
                            }
                        }
                    }

                    for (int i = 0; i < ds.Tables[2].Rows.Count; i++)
                    {
                        if (Convert.ToString(ds.Tables[2].Rows[i]["SubGroupName"]).Trim() != Convert.ToString(FlexStkDet[1, FlexStkDet.Cols - 1]).Trim())
                        {
                            if (FlexStkDet.Cols - 1 > 5)
                            {
                                if (Convert.ToString(FlexStkDet[2, FlexStkDet.Cols - 1]).Trim() != "SUB TOTAL")
                                {
                                    FlexStkDet.Cols += 1;
                                    FlexStkDet[1, FlexStkDet.Cols - 1] = ds.Tables[2].Rows[i - 1]["SubGroupName"];
                                    FlexStkDet[2, FlexStkDet.Cols - 1] = "SUB TOTAL";
                                    FlexStkDet[3, FlexStkDet.Cols - 1] = "SUB TOTAL";
                                    FlexStkDet.set_MergeCol(FlexStkDet.Cols - 1, true);
                                    FlexStkDet.set_ColWidth(FlexStkDet.Cols - 1, 60);
                                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 4, FlexStkDet.Cols - 1, FlexStkDet.Rows - 1, FlexStkDet.Cols - 1, true);
                                }
                            }
                        }
                        FlexStkDet.Cols += 1;
                        FlexStkDet[1, FlexStkDet.Cols - 1] = ds.Tables[2].Rows[i]["SubGroupName"];
                        FlexStkDet[2, FlexStkDet.Cols - 1] = ds.Tables[2].Rows[i]["ItemCode"];
                        FlexStkDet[3, FlexStkDet.Cols - 1] = ds.Tables[2].Rows[i]["ItemName"];
                        FlexStkDet.set_ColWidth(FlexStkDet.Cols - 1, 70);
                    }

                    FlexStkDet.Cols += 1;
                    FlexStkDet[1, FlexStkDet.Cols - 1] = FlexStkDet[1, FlexStkDet.Cols - 2];
                    FlexStkDet[2, FlexStkDet.Cols - 1] = "SUB TOTAL";
                    FlexStkDet[3, FlexStkDet.Cols - 1] = "SUB TOTAL";
                    FlexStkDet.set_MergeCol(FlexStkDet.Cols - 1, true);
                    FlexStkDet.set_ColWidth(FlexStkDet.Cols - 1, 60);
                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 4, FlexStkDet.Cols - 1, FlexStkDet.Rows - 1, FlexStkDet.Cols - 1, true);
                    for (int i = 4; i < FlexStkDet.Rows; i++)
                    {
                        for (int j = 0; j < ds.Tables[3].Rows.Count; j++)
                        {
                            if (Convert.ToString(ds.Tables[3].Rows[j]["ARDCode"]).Trim() == Convert.ToString(FlexStkDet[i, 0]).Trim())
                            {
                                for (int k = 5; k < FlexStkDet.Cols; k++)
                                {
                                    if (Convert.ToString(ds.Tables[3].Rows[j]["ItemCode"]).Trim() == Convert.ToString(FlexStkDet[2, k]).Trim())
                                    {
                                        if (Math.Round(Convert.ToDouble(ds.Tables[3].Rows[j]["StockQty"])) > 0)
                                        {
                                            FlexStkDet[i, k] = Math.Round(Convert.ToDouble(ds.Tables[3].Rows[j]["StockQty"]));
                                            //ldblSubTotal += Math.Round(Convert.ToDouble(ds.Tables[3].Rows[j]["StockQty"]));
                                            //MessageBox.Show(Convert.ToString(ldblSubTotal));
                                        }
                                    }                                   
                                }
                            }
                        } 
                    }

                    for (int i = 4; i < FlexStkDet.Rows; i++)
                    {
                        ldblSubTotal = 0.0;
                        for (int j = 5; j < FlexStkDet.Cols; j++)
                        {
                            if (Convert.ToString(FlexStkDet[2, j]).Trim() == "SUB TOTAL")
                            {
                                if (ldblSubTotal > 0)
                                {
                                    FlexStkDet[i, j] = ldblSubTotal;
                                }
                                ldblSubTotal = 0.0;
                            }
                            else
                            {
                                ldblSubTotal += Convert.ToDouble(FlexStkDet[i, j]);
                            }
                        }
                    }
                    FlexStkDet.Rows += 1;

                    FlexStkDet[FlexStkDet.Rows - 1, 1] = "TOTAL";
                    for (int i = 5; i < FlexStkDet.Cols; i++)
                    {
                        FlexStkDet[FlexStkDet.Rows - 1, i] = FlexStkDet.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 4, i, FlexStkDet.Rows - 2, i);
                    }
                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexStkDet.Cols - 1, "CONSOLIDATED DISTRIBUTOR STOCK STATUS AS ON : " + DtpToDate.Value.ToString("dd-MM-yyyy"));
                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, FlexStkDet.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, FlexStkDet.Cols - 1, true);
                    FlexStkDet.set_MergeRow(0, true);
                    FlexStkDet.set_MergeRow(1, true);
                    FlexStkDet.set_MergeCol(0, true);
                    FlexStkDet.set_MergeCol(1, true);
                    FlexStkDet.set_MergeCol(2, true);
                    FlexStkDet.set_MergeCol(3, true);
                    FlexStkDet.set_MergeCol(4, true);
                    FlexStkDet.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexStkDet.Rows - 1, 0, FlexStkDet.Rows - 1, FlexStkDet.Cols - 1, true);
                }
                this.Cursor = Cursors.Default;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); 
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlexStkDet.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message,this.Text,MessageBoxButtons.OK,MessageBoxIcon.Error); 
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

        }
    }
}
