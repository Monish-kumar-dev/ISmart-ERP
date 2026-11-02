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
    public partial class FrmSacDashBoard : Form

    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmSacDashBoard()
        {
            InitializeComponent();
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
        
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            
                 DataTable Data1 = new DataTable();

                 Data1 = BL.SelectSACGraphicalReport(MdlAuto.StrAccYear, "Tariffqty");
                if (Data1.Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    this.chart1.ForeColor = Color.LightGray;
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("TARIFF CODE");
                    chart1.Series["TARIFF CODE"].Color = Color.LightGreen;
                    ChartArea CA = chart1.ChartAreas[0];
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                    this.chart1.Titles.Add("INVOICE QUANTITY BASED ON TARIFFNO");
                    this.chart1.Palette = ChartColorPalette.Excel;
                    chart1.Series["TARIFF CODE"].IsValueShownAsLabel = false;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;

                    chart1.ChartAreas["ChartArea1"].AxisX.LabelStyle.Font = new System.Drawing.Font("Trebuchet MS", 9, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.LabelStyle.Font = new System.Drawing.Font("Trebuchet MS", 9, System.Drawing.FontStyle.Bold);  
            
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "TARIFF CODE";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "INVOICE QUANTITY";

                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Black;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Black;

                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS",16, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 16, System.Drawing.FontStyle.Bold);

                    if (CmbChartType.Text == "Bar")
                    {

                        chart1.Series["TARIFF CODE"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {

                        chart1.Series["TARIFF CODE"].ChartType = SeriesChartType.Column;
                    }

                    else if (CmbChartType.Text == "Line")
                    {

                        chart1.Series["TARIFF CODE"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {

                        chart1.Series["TARIFF CODE"].ChartType = SeriesChartType.Pie;
                    }

                    chart1.Series["TARIFF CODE"].XValueMember = "TariffCode";
                    chart1.Series["TARIFF CODE"].YValueMembers = "Quantity";
                    chart1.DataSource = Data1;
                    chart1.DataBind();

                }

                else
                {
                    chart1.Update();
                   // GrdSummary.DataSource = null;
                   // GrdSummary.Rows.Count = 1;
                }


                DataTable Data2 = new DataTable();

                Data2 = BL.SelectSACGraphicalReport(MdlAuto.StrAccYear, "TariffAmount");
                if (Data2.Rows.Count > 0)
                {
                    this.chart2.Series.Clear();
                    chart2.ChartAreas.Clear();
                    this.chart2.Titles.Clear();
                    this.chart2.ForeColor = Color.LightGray;
                    chart2.ChartAreas.Add("ChartArea1");
                    chart2.Series.Add("INVOICE AMOUNT");
                    chart2.Series["INVOICE AMOUNT"].Color = Color.LightGreen;
                    ChartArea CA = chart2.ChartAreas[0];
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart2.BackColor = CA.BackColor;
                    this.chart2.Titles.Add("INVOICE AMOUNT BASED ON TARIFFNO");
                    this.chart2.Palette = ChartColorPalette.Excel;
                    chart2.Series["INVOICE AMOUNT"].IsValueShownAsLabel = false;
                    chart2.ChartAreas["ChartArea1"].AxisX.Interval = 1;

                    chart2.ChartAreas["ChartArea1"].AxisX.LabelStyle.Font = new System.Drawing.Font("Trebuchet MS", 9, System.Drawing.FontStyle.Bold);
                    chart2.ChartAreas["ChartArea1"].AxisY.LabelStyle.Font = new System.Drawing.Font("Trebuchet MS", 9, System.Drawing.FontStyle.Bold);

                    chart2.ChartAreas["ChartArea1"].AxisX.Title = "TARIFF CODE";
                    chart2.ChartAreas["ChartArea1"].AxisY.Title = "INVOICE AMOUNT";

                    chart2.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Black;
                    chart2.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Black;

                    chart2.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 16, System.Drawing.FontStyle.Bold);
                    chart2.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 16, System.Drawing.FontStyle.Bold);

                    if (CmbChartType.Text == "Bar")
                    {

                        chart2.Series["INVOICE AMOUNT"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {

                        chart2.Series["INVOICE AMOUNT"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {

                        chart2.Series["INVOICE AMOUNT"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {

                        chart2.Series["INVOICE AMOUNT"].ChartType = SeriesChartType.Pie;
                    }

                    chart2.Series["INVOICE AMOUNT"].XValueMember = "HSNNO";
                    chart2.Series["INVOICE AMOUNT"].YValueMembers = "TOTALAMOUNT";
                    chart2.DataSource = Data2;
                    chart2.DataBind();

                }

                else
                {
                    chart2.Update();
                    // GrdSummary.DataSource = null;
                    // GrdSummary.Rows.Count = 1;
                }


        }
    }
}
