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
    public partial class FrmProgramPlanVsActual : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet dt = new DataSet();
        DataTable SelectData = new DataTable();
        public FrmProgramPlanVsActual()
        {
            InitializeComponent();
        }

        private void FrmProgramPlanVsActual_Load(object sender, EventArgs e)
        {
            System.Data.DataSet Data = new System.Data.DataSet();
            Data = BL.SelectProgramPlanvsActual("", "", "MachineCode", "", "");
            ChkListMainGroup.DataSource = Data.Tables[0];
            ChkListMainGroup.DisplayMember = "ProgramName";
            ChkListMainGroup.ValueMember = "ProgramName";
            ChkMainGroupAll.Checked = true;

        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (cbomonth.Text != "")
            {
                string date;
                FLXMaintenPlanActual.Rows = 0;
                FLXMaintenPlanActual.Cols = 0;
                FLXMaintenPlanActual.Rows += 1;
                FLXMaintenPlanActual.set_RowHeight(FLXMaintenPlanActual.Rows - 1, 50);
                FLXMaintenPlanActual.Cols += 2;
                FLXMaintenPlanActual.FixedCols = 1;
                FLXMaintenPlanActual.FixedRows = 1;
                FLXMaintenPlanActual.FixedCols = 4;
                FLXMaintenPlanActual.ColumnCollection[0].Width = 300;
                FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, FLXMaintenPlanActual.Cols - 2] = "Program Name";
                DateTime monthStartDate = new DateTime(DateTime.Now.Year, cbomonth.SelectedIndex + 1, 1);
                int daysInMonth = DateTime.DaysInMonth(DateTime.Now.Year, cbomonth.SelectedIndex + 1);
                DateTime monthEndDate = new DateTime(DateTime.Now.Year, cbomonth.SelectedIndex + 1, daysInMonth);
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
                dt = BL.SelectProgramPlanvsActual(monthStartDate.ToString(), monthEndDate.ToString(), "Date", XML, "");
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
                    for (int j = 0; j < dt.Tables[1].Rows.Count; j++)
                    {
                        FLXMaintenPlanActual.Rows += 2;
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 1] = "Plan";
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2,0] = dt.Tables[1].Rows[j]["ProgramName"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 0] = dt.Tables[1].Rows[j]["ProgramName"].ToString();
                        FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1] = "Actual";
                        if (FLXMaintenPlanActual.Cols > 0)
                        {
                            for (int m = 2; m < FLXMaintenPlanActual.Cols; m++)
                            {

                                date = Convert.ToString(FLXMaintenPlanActual[0, m].ToString());
                                if (Convert.ToString(FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 2, 1]) == "Plan")
                                {
                                    var Results = from Row in dt.Tables[1].AsEnumerable()
                                                  where Row.Field<int>("PlanDate") == Convert.ToInt32(FLXMaintenPlanActual[0, m].ToString()) &&
                                                  Row.Field<string>("ProgramName") == Convert.ToString(dt.Tables[1].Rows[j]["ProgramName"])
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
                                        FLXMaintenPlanActual.CellBackColor = Color.LightGreen;
                                        FLXMaintenPlanActual.Col = m;
                                        FLXMaintenPlanActual.Row = FLXMaintenPlanActual.Rows - 1;
                                        FLXMaintenPlanActual.CellBackColor = Color.Red;
                                    }
                                }
                                if (Convert.ToString(FLXMaintenPlanActual[FLXMaintenPlanActual.Rows - 1, 1]) == "Actual")
                                {
                                    var Results = from Row in dt.Tables[1].AsEnumerable()
                                                  where Row.Field<int>("ProgramStartDate") == Convert.ToInt32(FLXMaintenPlanActual[0, m].ToString()) &&
                                                  Row.Field<string>("ProgramName") == Convert.ToString(dt.Tables[1].Rows[j]["ProgramName"])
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
                    FLXMaintenPlanActual.set_MergeCol(0, true);
                    //FLXMaintenPlanActual.set_MergeCol(1, true);
                    //FLXMaintenPlanActual.set_MergeCol(2, true);
                    FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, FLXMaintenPlanActual.Cols - 1, true);
                    FLXMaintenPlanActual.AllowMerging = AllowMergingEnum.Free;
                    FLXMaintenPlanActual.CellAlignment = C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter;
                    FLXMaintenPlanActual.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FLXMaintenPlanActual.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FLXMaintenPlanActual.AutoSizeCols();
                    FLXMaintenPlanActual.set_ColWidth(2, 70);
                    FLXMaintenPlanActual.set_ColWidth(1, 100);
                }
               


            }
            else
            {
                MessageBox.Show("Month Sholud not be empty", SW.strCompanyName);
                cbomonth.Focus();
                return;
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            cbomonth.SelectedIndex = -1;
            FLXMaintenPlanActual.Rows = 1;
            txtyear.Text = "";
            System.Data.DataSet Data = new System.Data.DataSet();
            Data = BL.SelectProgramPlanvsActual("", "", "MachineCode", "", "");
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
