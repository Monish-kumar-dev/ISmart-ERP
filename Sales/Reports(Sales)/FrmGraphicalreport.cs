using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Windows.Forms.DataVisualization.Charting;

namespace SWOT_MFG
{
    public partial class FrmGraphicalreport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();   
        public FrmGraphicalreport()
        {
            InitializeComponent();
        }


        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            DataTable Data1 = new DataTable();
            if (CmbType.Text == "Schedule Summary")
            {
                Data1 = BL.SelectGraphicalReport(MdlAuto.StrAccYear, "ScheduleSummary");
                if (Data1.Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Qty");
                    chart1.Series.Add("Amount");
                    chart1.Series["Qty"].Color = Color.Yellow;
                    chart1.Series["Amount"].Color = Color.Blue;
                    this.chart1.Titles.Add("Schedule Summary");
                    this.chart1.Palette = ChartColorPalette.Excel;
                    chart1.Series["Qty"].IsValueShownAsLabel = true;
                    chart1.Series["Amount"].IsValueShownAsLabel = true;
                    if (CmbChartType.Text == "Bar")
                    {
                        chart1.Series["Qty"].ChartType = SeriesChartType.Bar;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {
                        chart1.Series["Qty"].ChartType = SeriesChartType.Column;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {
                        chart1.Series["Qty"].ChartType = SeriesChartType.Line;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {
                        chart1.Series["Qty"].ChartType = SeriesChartType.Pie;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Pie;
                    }
                    chart1.Series["Qty"].XValueMember = "ScheduleMonth";
                    chart1.Series["Qty"].YValueMembers = "ScheduleQty";
                    chart1.Series["Amount"].YValueMembers = "Amount";
                    chart1.DataSource = Data1;
                    chart1.DataBind();
                    GrdSummary.DataSource = Data1;
                    SW.SWRowHeaderNocomp(GrdSummary);
                }
                else
                {
                    chart1.Update();
                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 1;
                }
            }
            else if (CmbType.Text == "Schedule Vs Invoice")
            {
                Data1 = BL.SelectGraphicalReport(MdlAuto.StrAccYear, "Schedule Vs Invoice");
                if (Data1.Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Schedule Qty");
                    chart1.Series.Add("Despatch Qty");
                    chart1.Series.Add("invoice Qty");
                    chart1.Series["Schedule Qty"].Color = Color.Green;
                    chart1.Series["Despatch Qty"].Color = Color.Yellow;
                    chart1.Series["invoice Qty"].Color = Color.Blue;
                    this.chart1.Titles.Add("Schedule Vs Invoice");
                    if (CmbChartType.Text == "Bar")
                    {
                        chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Bar;
                        chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Bar;
                        chart1.Series["invoice Qty"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {
                        chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Column;
                        chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Column;
                        chart1.Series["invoice Qty"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {
                        chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Line;
                        chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Line;
                        chart1.Series["invoice Qty"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {
                        chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Pie;
                        chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Pie;
                        chart1.Series["invoice Qty"].ChartType = SeriesChartType.Pie;
                    }

                    chart1.Series["invoice Qty"].IsValueShownAsLabel = true;
                    chart1.Series["Schedule Qty"].IsValueShownAsLabel = true;
                    chart1.Series["Despatch Qty"].IsValueShownAsLabel = true;
                    //chart1.Series["Schedule Qty"].Points[0].AxisLabel = "Schedule Qty";
                    //chart1.Series["Despatch Qty"].Points[1].AxisLabel = "Despatch Qty";
                    //chart1.Series["invoice Qty"].Points[2].AxisLabel = "invoice Qty";

                    this.chart1.Palette = ChartColorPalette.Excel;
                    chart1.Series["Schedule Qty"].XValueMember = "ScheduleMonth";
                    chart1.Series["Schedule Qty"].YValueMembers = "SchQty";
                    chart1.Series["Despatch Qty"].YValueMembers = "DespatchQty";
                    chart1.Series["invoice Qty"].YValueMembers = "InvoiceQty";
                    chart1.DataSource = Data1;
                    chart1.DataBind();
                    GrdSummary.DataSource = Data1;
                    SW.SWRowHeaderNocomp(GrdSummary);
                }
                else
                {
                    chart1.Update();
                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 1;
                }
                if (Chk3D.Checked == true)
                {
                    chart1.ChartAreas["ChartArea1"].Area3DStyle.Enable3D = true;
                    chart1.ChartAreas["ChartArea1"].AxisY.IsMarginVisible = true;
                }
            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            chart1.Update();
            GrdSummary.DataSource = null;
            GrdSummary.Rows.Count = 1;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmScheduleSummary_Load(object sender, EventArgs e)
        {
     
        }

      
    }
}
