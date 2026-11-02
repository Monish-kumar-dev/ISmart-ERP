using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmTrainingCalendarReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet dt = new DataSet();
        DataTable SelectData = new DataTable();
        public FrmTrainingCalendarReport()
        {
            InitializeComponent();
        }

        private void FrmTrainingCalendarReport_Load(object sender, EventArgs e)
        {
            System.Data.DataSet Data = new System.Data.DataSet();
            Data = BL.SelectTrainingCalendarPlanvsActual("", "", "MachineCode", "", "");
            ChkListMainGroup.DataSource = Data.Tables[0];
            ChkListMainGroup.DisplayMember = "ProgramName";
            ChkListMainGroup.ValueMember = "ProgramName";
            ChkMainGroupAll.Checked = true;

        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (txtyear.Text != "")
            {
                string date;

                FLXMaintenPlanActual.Rows = 0;
                FLXMaintenPlanActual.Cols = 0;
                FLXMaintenPlanActual.Rows += 1;
                FLXMaintenPlanActual.set_RowHeight(FLXMaintenPlanActual.Rows - 1, 50);
                FLXMaintenPlanActual.Cols += 4;
                FLXMaintenPlanActual.FixedCols = 1;
                FLXMaintenPlanActual.FixedRows = 1;
                FLXMaintenPlanActual.FixedCols = 4;
                FLXMaintenPlanActual.ColumnCollection[0].Width = 50;
                FLXMaintenPlanActual.ColumnCollection[1].Width = 200;
                FLXMaintenPlanActual.ColumnCollection[2].Width = 100;
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = "SL.No";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = "Title of Training";
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 2] = "Category";
                System.Data.DataTable DtData = new System.Data.DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ProgramName", typeof(string)));

                foreach (var item in ChkListMainGroup.CheckedItems)
                {
                    var row = (item as DataRowView).Row;
                    DRow = DtData.NewRow();
                    DRow["ProgramName"] = row["ProgramName"];
                    DtData.Rows.Add(DRow);
                }
                DataSet DS = new DataSet();
                DS.Tables.Add(DtData);
                string XML = DS.GetXml();
                dt = BL.SelectTrainingCalendarPlanvsActual("", txtyear.Text, "Date", XML, "");
                if (dt.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                    {
                        FLXMaintenPlanActual.Cols += 1;
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, FLXMaintenPlanActual.Cols - 1] = dt.Tables[0].Rows[i]["Date"].ToString();
                    }
                }

                if (dt.Tables[1].Rows.Count > 0)
                {
                    for (int j = 0; j < dt.Tables[3].Rows.Count; j++)
                    {
                        FLXMaintenPlanActual.Rows += 3;
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 3] = "Plan";
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 0] = dt.Tables[3].Rows[j]["slno"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = dt.Tables[3].Rows[j]["slno"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 1] = dt.Tables[3].Rows[j]["ProgramName"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = dt.Tables[3].Rows[j]["ProgramName"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 2] = dt.Tables[3].Rows[j]["Training"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 2] = dt.Tables[3].Rows[j]["Training"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 3] = "Actual";
                        if (FLXMaintenPlanActual.Cols > 0)
                        {
                            for (int m = 4; m < FLXMaintenPlanActual.Cols; m++)
                            {

                                date = Convert.ToString(FLXMaintenPlanActual[0, m].ToString());
                                if (Convert.ToString(FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 3]) == "Plan")
                                {
                                    var Results = from Row in dt.Tables[1].AsEnumerable()
                                                  where Row.Field<string>("PlanDate") == Convert.ToString(FLXMaintenPlanActual[0, m].ToString()) &&
                                                  Row.Field<string>("ProgramName") == Convert.ToString(dt.Tables[3].Rows[j]["ProgramName"])
                                                  select Row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        FLXMaintenPlanActual.Col = m;
                                        FLXMaintenPlanActual.Row = FLXMaintenPlanActual.Rows - 2;
                                        FLXMaintenPlanActual.CellBackColor = Color.Red;
                                        //FLXMaintenPlanActual.Col = m;
                                        //FLXMaintenPlanActual.Row = FLXMaintenPlanActual.Rows - 1;
                                        //FLXMaintenPlanActual.CellBackColor = Color.LightGreen;
                                    }
                                }
                                if (Convert.ToString(FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 3]) == "Actual")
                                {
                                    var Results = from Row in dt.Tables[1].AsEnumerable()
                                                  where Row.Field<string>("ProgramStartDate") == Convert.ToString(FLXMaintenPlanActual[0, m].ToString()) &&
                                                  Row.Field<string>("ProgramName") == Convert.ToString(dt.Tables[3].Rows[j]["ProgramName"])
                                                  select Row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        FLXMaintenPlanActual.Col = m;
                                        FLXMaintenPlanActual.Row = FLXMaintenPlanActual.Rows - 1;
                                        FLXMaintenPlanActual.CellBackColor = Color.LightGreen;
                                    }
                                }
                            }
                        }
                    }
                    FLXMaintenPlanActual.Cols += 1;
                    FLXMaintenPlanActual[0, FLXMaintenPlanActual.Cols - 1] = "TOTAL";
                    for (int k = 0; k < dt.Tables[2].Rows.Count; k++)
                    {
                        for (int l = 1; l < FLXMaintenPlanActual.Rows; l++)
                        {
                            if (Convert.ToString(FLXMaintenPlanActual[l, 1]) == Convert.ToString(dt.Tables[2].Rows[k]["ProgramName"]))
                            {
                                FLXMaintenPlanActual[l, FLXMaintenPlanActual.Cols - 1] = Convert.ToString(dt.Tables[2].Rows[k]["cnt"]);
                            }
                        }
                    }

                    FLXMaintenPlanActual.set_MergeCol(0, true);
                    FLXMaintenPlanActual.set_MergeCol(1, true);
                    FLXMaintenPlanActual.set_MergeCol(2, true);
                    FLXMaintenPlanActual.set_MergeCol(FLXMaintenPlanActual.Cols - 1, true);
                    FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, FLXMaintenPlanActual.Cols - 1, true);
                    FLXMaintenPlanActual.AllowMerging = AllowMergingEnum.Free;
                    FLXMaintenPlanActual.CellAlignment = C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter;
                    FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FLXMaintenPlanActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FLXMaintenPlanActual.AutoSizeCols();
                    FLXMaintenPlanActual.set_ColWidth(2, 70);
                    FLXMaintenPlanActual.set_ColWidth(1, 100);
                    FLXMaintenPlanActual.set_ColHidden(3, true);


                    for (int i = 1; i < FLXMaintenPlanActual.Rows; i++)
                    {
                        if (Convert.ToString(FLXMaintenPlanActual[i, 1]) == "")
                        {
                            FLXMaintenPlanActual.set_RowHidden(i, true);
                        }
                    }
                }
               


            }
            else
            {
                MessageBox.Show("Year Sholud not be empty", SW.strCompanyName);
                txtyear.Focus();
                return;
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FLXMaintenPlanActual.Rows = 1;
            txtyear.Text = "";
            System.Data.DataSet Data = new System.Data.DataSet();
            Data = BL.SelectTrainingCalendarPlanvsActual("", "", "MachineCode", "", "");
            ChkListMainGroup.DataSource = Data.Tables[0];
            ChkListMainGroup.DisplayMember = "ProgramName";
            ChkListMainGroup.ValueMember = "ProgramName";
            ChkMainGroupAll.Checked = true;
            for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
            {
                ChkListMainGroup.SetItemChecked(i, false);
            }
            ChkMainGroupAll.Checked = true;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FLXMaintenPlanActual.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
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
    }
}
