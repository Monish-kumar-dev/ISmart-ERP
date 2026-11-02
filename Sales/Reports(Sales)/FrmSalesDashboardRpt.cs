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
//using System.Threading;


namespace SWOT_MFG
{
    public partial class FrmSalesDashboardRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmSalesDashboardRpt()
        {
            InitializeComponent();
        }


        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            DataTable Data1 = new DataTable();
            //if (CmbType.Text == "Schedule Summary")
            //{
                Data1 = BL.SelectSaleGraphicalReport(MdlAuto.StrAccYear, "InvoiceCustomer");
                if (Data1.Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    //chart1.Series.Add("Qty");
                    chart1.Series.Add("Amount");
                    //chart1.Series["Qty"].Color = Color.Yellow;
                    chart1.Series["Amount"].Color = Color.Blue;
                    ChartArea CA = chart1.ChartAreas[0];
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                    this.chart1.Titles.Add("Customer");
                    this.chart1.Palette = ChartColorPalette.Excel;
                    //chart1.Series["Qty"].IsValueShownAsLabel = true;
                    chart1.Series["Amount"].IsValueShownAsLabel = false;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Customer";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Quantity";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    if (CmbChartType.Text == "Bar")
                    {
                       // chart1.Series["Qty"].ChartType = SeriesChartType.Bar;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {
                     //   chart1.Series["Qty"].ChartType = SeriesChartType.Column;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {
                     //   chart1.Series["Qty"].ChartType = SeriesChartType.Line;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {
                        //chart1.Series["Qty"].ChartType = SeriesChartType.Pie;
                        chart1.Series["Amount"].ChartType = SeriesChartType.Pie;
                    }
                    chart1.Series["Amount"].XValueMember = "CustomerName";
                    chart1.Series["Amount"].YValueMembers = "Amount";
                    //chart1.Series["Amount"].YValueMembers = "Amount";
                    chart1.DataSource = Data1;
                    chart1.DataBind();
                    //Thread.Sleep(5000);
                  //  GrdSummary.DataSource = Data1;
                    //SW.SWRowHeaderNocomp(GrdSummary);
                }
                else
                {
                    chart1.Update();
                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 1;
                }
                DataTable Data2 = new DataTable();
                Data2 = BL.SelectSaleGraphicalReport(MdlAuto.StrAccYear, "InvoicePart");
                if (Data2.Rows.Count > 0)
                {
                    this.chart2.Series.Clear();
                    chart2.ChartAreas.Clear();
                    this.chart2.Titles.Clear();
                    chart2.ChartAreas.Add("ChartArea2");
                    //chart1.Series.Add("Qty");
                    chart2.Series.Add("Amount");
                    //chart1.Series["Qty"].Color = Color.Yellow;
                    chart2.Series["Amount"].Color = Color.Blue;
                    this.chart2.Titles.Add("Partcode");
                    this.chart2.Palette = ChartColorPalette.Excel;
                    ChartArea CA = chart2.ChartAreas[0];
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart2.BackColor = CA.BackColor;
                    chart2.ChartAreas["ChartArea2"].AxisX.Interval = 1;
                    chart2.ChartAreas["ChartArea2"].AxisX.Title = "Part Code";
                    chart2.ChartAreas["ChartArea2"].AxisY.Title = "Quantity";
                    chart2.ChartAreas["ChartArea2"].AxisX.TitleForeColor = Color.Purple;
                    chart2.ChartAreas["ChartArea2"].AxisY.TitleForeColor = Color.Purple;
                    chart2.ChartAreas["ChartArea2"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart2.ChartAreas["ChartArea2"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    //chart1.Series["Qty"].IsValueShownAsLabel = true;
                    chart2.Series["Amount"].IsValueShownAsLabel = false;
                    if (CmbChartType.Text == "Bar")
                    {
                        // chart1.Series["Qty"].ChartType = SeriesChartType.Bar;
                        chart2.Series["Amount"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {
                        //   chart1.Series["Qty"].ChartType = SeriesChartType.Column;
                        chart2.Series["Amount"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {
                        //   chart1.Series["Qty"].ChartType = SeriesChartType.Line;
                        chart2.Series["Amount"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {
                        //chart1.Series["Qty"].ChartType = SeriesChartType.Pie;
                        chart2.Series["Amount"].ChartType = SeriesChartType.Pie;
                    }
                    chart2.Series["Amount"].XValueMember = "Partcode";
                    chart2.Series["Amount"].YValueMembers = "Amount";
                    //chart1.Series["Amount"].YValueMembers = "Amount";
                    chart2.DataSource = Data2;
                    chart2.DataBind();
                    //Thread.Sleep(5000);
                    //  GrdSummary.DataSource = Data1;
                    //SW.SWRowHeaderNocomp(GrdSummary);
                }
                else
                {
                    chart2.Update();
                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 1;
                }
           // }
            //else if (CmbType.Text == "Schedule Vs Invoice")
            //{
            //    Data1 = BL.SelectGraphicalReport(MdlAuto.StrAccYear, "Schedule Vs Invoice");
            //    if (Data1.Rows.Count > 0)
            //    {
            //        this.chart1.Series.Clear();
            //        chart1.ChartAreas.Clear();
            //        this.chart1.Titles.Clear();
            //        chart1.ChartAreas.Add("ChartArea1");
            //        chart1.Series.Add("Schedule Qty");
            //        chart1.Series.Add("Despatch Qty");
            //        chart1.Series.Add("invoice Qty");
            //        chart1.Series["Schedule Qty"].Color = Color.Green;
            //        chart1.Series["Despatch Qty"].Color = Color.Yellow;
            //        chart1.Series["invoice Qty"].Color = Color.Blue;
            //        this.chart1.Titles.Add("Schedule Vs Invoice");
            //        if (CmbChartType.Text == "Bar")
            //        {
            //            chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Bar;
            //            chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Bar;
            //            chart1.Series["invoice Qty"].ChartType = SeriesChartType.Bar;
            //        }
            //        else if (CmbChartType.Text == "Column")
            //        {
            //            chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Column;
            //            chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Column;
            //            chart1.Series["invoice Qty"].ChartType = SeriesChartType.Column;
            //        }
            //        else if (CmbChartType.Text == "Line")
            //        {
            //            chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Line;
            //            chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Line;
            //            chart1.Series["invoice Qty"].ChartType = SeriesChartType.Line;
            //        }
            //        else if (CmbChartType.Text == "Pie")
            //        {
            //            chart1.Series["Schedule Qty"].ChartType = SeriesChartType.Pie;
            //            chart1.Series["Despatch Qty"].ChartType = SeriesChartType.Pie;
            //            chart1.Series["invoice Qty"].ChartType = SeriesChartType.Pie;
            //        }

            //        chart1.Series["invoice Qty"].IsValueShownAsLabel = true;
            //        chart1.Series["Schedule Qty"].IsValueShownAsLabel = true;
            //        chart1.Series["Despatch Qty"].IsValueShownAsLabel = true;
            //        //chart1.Series["Schedule Qty"].Points[0].AxisLabel = "Schedule Qty";
            //        //chart1.Series["Despatch Qty"].Points[1].AxisLabel = "Despatch Qty";
            //        //chart1.Series["invoice Qty"].Points[2].AxisLabel = "invoice Qty";

            //        this.chart1.Palette = ChartColorPalette.Excel;
            //        chart1.Series["Schedule Qty"].XValueMember = "ScheduleMonth";
            //        chart1.Series["Schedule Qty"].YValueMembers = "SchQty";
            //        chart1.Series["Despatch Qty"].YValueMembers = "DespatchQty";
            //        chart1.Series["invoice Qty"].YValueMembers = "InvoiceQty";
            //        chart1.DataSource = Data1;
            //        chart1.DataBind();
            //        GrdSummary.DataSource = Data1;
            //        SW.SWRowHeaderNocomp(GrdSummary);
            //    }
            //    else
            //    {
            //        chart1.Update();
            //        GrdSummary.DataSource = null;
            //        GrdSummary.Rows.Count = 1;
            //    }
            //    if (Chk3D.Checked == true)
            //    {
            //        chart1.ChartAreas["ChartArea1"].Area3DStyle.Enable3D = true;
            //        chart1.ChartAreas["ChartArea1"].AxisY.IsMarginVisible = true;
            //    }
            //}
               // this.BringToFront();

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

        private void splitContainer1_Panel2_Paint(object sender, PaintEventArgs e)
        {

        }

        private void chart2_Click(object sender, EventArgs e)
        {

        }

      
    }
}
