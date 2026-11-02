using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using C1.Win.C1Chart;
using System.Data;
using System.Windows.Forms;
using System.Drawing;

namespace SWOT_MFG
{
    class StackedBarChart
    {
        public void StackedSeries(C1Chart c1ChartSuppCredit, DataTable dt, string xaxis, string yaxis, string[] items, ProgressBar progressBar1)
        {
   
            double[] sales1 = new double[items.Length];
            double[] sales2 = new double[items.Length];
            double[] sales3 = new double[items.Length];
            double[] sales4 = new double[items.Length];
            double[] sales5 = new double[items.Length];
            double[] sales6 = new double[items.Length];
            double[] sales7 = new double[items.Length];
            double[] sales8 = new double[items.Length];
            double[] sales9 = new double[items.Length];
            double[] sales10 = new double[items.Length];
            double[] sales11 = new double[items.Length];
            double[] sales12 = new double[items.Length];
            double[] sales13 = new double[items.Length];
            double[] sales14 = new double[items.Length];
            double[] sales15 = new double[items.Length];
            double[] sales16 = new double[items.Length];
            double[] sales17 = new double[items.Length];
            double[] sales18 = new double[items.Length];
            double[] sales19 = new double[items.Length];
            double[] sales20 = new double[items.Length];
            double[] sales21 = new double[items.Length];
            double[] sales22 = new double[items.Length];
            double[] sales23 = new double[items.Length];
            double[] sales24 = new double[items.Length];
            double[] sales25 = new double[items.Length];
            double[] sales26 = new double[items.Length];
            double[] sales27 = new double[items.Length];
            double[] sales28 = new double[items.Length];
            double[] sales29 = new double[items.Length];
            double[] sales30 = new double[items.Length];

            Blayer BL=new Blayer();
            string ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

            }
            else
            {
                return;
            }
            if (dt.Rows.Count == 1)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 75;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);
                progressBar1.Value = 99;
                Num(progressBar1);
            }
            else if (dt.Rows.Count == 2)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                  C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);
            }
            else if (dt.Rows.Count == 3)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 79;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);
            }
            else if (dt.Rows.Count == 4)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);
            }
            else if (dt.Rows.Count == 5)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);
            }
            else if (dt.Rows.Count == 6)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);
            }
            else if (dt.Rows.Count == 7)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 75;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);
            }
            else if (dt.Rows.Count == 8)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 75;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);
            }
            else if (dt.Rows.Count == 9)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);
            }
            else if (dt.Rows.Count == 10)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);
            }
            else if (dt.Rows.Count == 11)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 73;
                Num(progressBar1);

                   C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                 C1.Win.C1Chart.ChartDataSeries dssup11 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);
            }
            else if (dt.Rows.Count == 12)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 73;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                 C1.Win.C1Chart.ChartDataSeries dssup11 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                 C1.Win.C1Chart.ChartDataSeries dssup12 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);
            }
            else if (dt.Rows.Count == 13)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 73;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 79;
                Num(progressBar1);

                 C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                 dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                 C1.Win.C1Chart.ChartDataSeries dssup11 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                 C1.Win.C1Chart.ChartDataSeries dssup12 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                  C1.Win.C1Chart.ChartDataSeries dssup13 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);
            }
            else if (dt.Rows.Count == 14)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);

                  C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                 C1.Win.C1Chart.ChartDataSeries dssup11 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                 C1.Win.C1Chart.ChartDataSeries dssup12 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                  C1.Win.C1Chart.ChartDataSeries dssup13 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                 C1.Win.C1Chart.ChartDataSeries dssup14 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);
            }
            else if (dt.Rows.Count == 15)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);

                   C1.Win.C1Chart.ChartDataSeries dssup1 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                  C1.Win.C1Chart.ChartDataSeries dssup2 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                 C1.Win.C1Chart.ChartDataSeries dssup3 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                 C1.Win.C1Chart.ChartDataSeries dssup4 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                 C1.Win.C1Chart.ChartDataSeries dssup5 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                 C1.Win.C1Chart.ChartDataSeries dssup6 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                 C1.Win.C1Chart.ChartDataSeries dssup7 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                 C1.Win.C1Chart.ChartDataSeries dssup8 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                 C1.Win.C1Chart.ChartDataSeries dssup9 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                 C1.Win.C1Chart.ChartDataSeries dssup10 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                 C1.Win.C1Chart.ChartDataSeries dssup11 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                 C1.Win.C1Chart.ChartDataSeries dssup12 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                  C1.Win.C1Chart.ChartDataSeries dssup13 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                 C1.Win.C1Chart.ChartDataSeries dssup14 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                 C1.Win.C1Chart.ChartDataSeries dssup15 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);
            }
            else if (dt.Rows.Count == 16)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);
            }
            else if (dt.Rows.Count == 17)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 74;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);
            }
            else if (dt.Rows.Count == 18)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 74;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);
            }
            else if (dt.Rows.Count == 19)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                    progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 74;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 78;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);
            }

            else if (dt.Rows.Count == 20)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 70;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 72;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 74;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 76;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 78;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);
            }

            else if (dt.Rows.Count == 21)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);
            }

            else if (dt.Rows.Count == 22)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 23;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 24;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 25;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 26;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 27;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 28;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 29;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 30;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 31;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 32;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 33;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 34;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                 progressBar1.Value = 35;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 36;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 37;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 38;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 39;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 40;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 78;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);
            }
            else if (dt.Rows.Count == 23)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);
            }
            else if (dt.Rows.Count == 24)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);
            }
            else if (dt.Rows.Count == 25)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 78;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);
            }
            else if (dt.Rows.Count == 26)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales26, dt, 26, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);

                C1.Win.C1Chart.ChartDataSeries dssup26 =
      c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup26.Label = Convert.ToString(dt.Rows[25][yaxis]);
                dssup26.AutoEnumerate = true;
                dssup26.Y.CopyDataIn(sales26);
            }
            else if (dt.Rows.Count == 27)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales26, dt, 26, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales27, dt, 27, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);

                C1.Win.C1Chart.ChartDataSeries dssup26 =
      c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup26.Label = Convert.ToString(dt.Rows[25][yaxis]);
                dssup26.AutoEnumerate = true;
                dssup26.Y.CopyDataIn(sales26);

                C1.Win.C1Chart.ChartDataSeries dssup27 =
     c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup27.Label = Convert.ToString(dt.Rows[26][yaxis]);
                dssup27.AutoEnumerate = true;
                dssup27.Y.CopyDataIn(sales27);
            }
            else if (dt.Rows.Count == 28)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales26, dt, 26, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales27, dt, 27, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales28, dt, 28, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);

                C1.Win.C1Chart.ChartDataSeries dssup26 =
      c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup26.Label = Convert.ToString(dt.Rows[25][yaxis]);
                dssup26.AutoEnumerate = true;
                dssup26.Y.CopyDataIn(sales26);

                C1.Win.C1Chart.ChartDataSeries dssup27 =
     c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup27.Label = Convert.ToString(dt.Rows[26][yaxis]);
                dssup27.AutoEnumerate = true;
                dssup27.Y.CopyDataIn(sales27);

                C1.Win.C1Chart.ChartDataSeries dssup28 =
 c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup28.Label = Convert.ToString(dt.Rows[27][yaxis]);
                dssup28.AutoEnumerate = true;
                dssup28.Y.CopyDataIn(sales28);
            }
            else if (dt.Rows.Count == 29)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales26, dt, 26, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales27, dt, 27, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales28, dt, 28, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales29, dt, 29, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);

                C1.Win.C1Chart.ChartDataSeries dssup26 =
      c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup26.Label = Convert.ToString(dt.Rows[25][yaxis]);
                dssup26.AutoEnumerate = true;
                dssup26.Y.CopyDataIn(sales26);

                C1.Win.C1Chart.ChartDataSeries dssup27 =
     c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup27.Label = Convert.ToString(dt.Rows[26][yaxis]);
                dssup27.AutoEnumerate = true;
                dssup27.Y.CopyDataIn(sales27);

                C1.Win.C1Chart.ChartDataSeries dssup28 =
 c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup28.Label = Convert.ToString(dt.Rows[27][yaxis]);
                dssup28.AutoEnumerate = true;
                dssup28.Y.CopyDataIn(sales28);

                C1.Win.C1Chart.ChartDataSeries dssup29 =
c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup29.Label = Convert.ToString(dt.Rows[28][yaxis]);
                dssup29.AutoEnumerate = true;
                dssup29.Y.CopyDataIn(sales29);
            }
            else if (dt.Rows.Count == 30)
            {
                fillData(out sales1, dt, 0, items.Length);
                progressBar1.Value = 41;
                Num(progressBar1);
                fillData(out sales2, dt, 1, items.Length);
                progressBar1.Value = 42;
                Num(progressBar1);
                fillData(out sales3, dt, 2, items.Length);
                progressBar1.Value = 43;
                Num(progressBar1);
                fillData(out sales4, dt, 3, items.Length);
                progressBar1.Value = 44;
                Num(progressBar1);
                fillData(out sales5, dt, 4, items.Length);
                progressBar1.Value = 45;
                Num(progressBar1);
                fillData(out sales6, dt, 5, items.Length);
                progressBar1.Value = 46;
                Num(progressBar1);
                fillData(out sales7, dt, 6, items.Length);
                progressBar1.Value = 47;
                Num(progressBar1);
                fillData(out sales8, dt, 7, items.Length);
                progressBar1.Value = 48;
                Num(progressBar1);
                fillData(out sales9, dt, 8, items.Length);
                progressBar1.Value = 49;
                Num(progressBar1);
                fillData(out sales10, dt, 9, items.Length);
                progressBar1.Value = 50;
                Num(progressBar1);
                fillData(out sales11, dt, 10, items.Length);
                progressBar1.Value = 51;
                Num(progressBar1);
                fillData(out sales12, dt, 11, items.Length);
                progressBar1.Value = 52;
                Num(progressBar1);
                fillData(out sales13, dt, 12, items.Length);
                progressBar1.Value = 53;
                Num(progressBar1);
                fillData(out sales14, dt, 13, items.Length);
                progressBar1.Value = 54;
                Num(progressBar1);
                fillData(out sales15, dt, 14, items.Length);
                progressBar1.Value = 55;
                Num(progressBar1);
                fillData(out sales16, dt, 15, items.Length);
                progressBar1.Value = 56;
                Num(progressBar1);
                fillData(out sales17, dt, 17, items.Length);
                progressBar1.Value = 57;
                Num(progressBar1);
                fillData(out sales18, dt, 18, items.Length);
                progressBar1.Value = 58;
                Num(progressBar1);
                fillData(out sales19, dt, 19, items.Length);
                progressBar1.Value = 59;
                Num(progressBar1);
                fillData(out sales20, dt, 20, items.Length);
                progressBar1.Value = 60;
                Num(progressBar1);
                fillData(out sales21, dt, 21, items.Length);
                progressBar1.Value = 61;
                Num(progressBar1);
                fillData(out sales22, dt, 22, items.Length);
                progressBar1.Value = 62;
                Num(progressBar1);
                fillData(out sales23, dt, 23, items.Length);
                progressBar1.Value = 63;
                Num(progressBar1);
                fillData(out sales24, dt, 24, items.Length);
                progressBar1.Value = 64;
                Num(progressBar1);
                fillData(out sales25, dt, 25, items.Length);
                progressBar1.Value = 65;
                Num(progressBar1);
                fillData(out sales26, dt, 26, items.Length);
                progressBar1.Value = 66;
                Num(progressBar1);
                fillData(out sales27, dt, 27, items.Length);
                progressBar1.Value = 67;
                Num(progressBar1);
                fillData(out sales28, dt, 28, items.Length);
                progressBar1.Value = 68;
                Num(progressBar1);
                fillData(out sales29, dt, 29, items.Length);
                progressBar1.Value = 69;
                Num(progressBar1);
                fillData(out sales30, dt, 30, items.Length);
                progressBar1.Value = 80;
                Num(progressBar1);

                C1.Win.C1Chart.ChartDataSeries dssup1 =
             c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup1.Label = Convert.ToString(dt.Rows[0][yaxis]);
                dssup1.AutoEnumerate = true;
                dssup1.X.CopyDataIn(items);
                dssup1.Y.CopyDataIn(sales1);

                C1.Win.C1Chart.ChartDataSeries dssup2 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup2.Label = Convert.ToString(dt.Rows[1][yaxis]);
                dssup2.AutoEnumerate = true;
                dssup2.Y.CopyDataIn(sales2);

                C1.Win.C1Chart.ChartDataSeries dssup3 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup3.Label = Convert.ToString(dt.Rows[2][yaxis]);
                dssup3.AutoEnumerate = true;
                dssup3.Y.CopyDataIn(sales3);

                C1.Win.C1Chart.ChartDataSeries dssup4 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup4.Label = Convert.ToString(dt.Rows[3][yaxis]);
                dssup4.AutoEnumerate = true;
                dssup4.Y.CopyDataIn(sales4);

                C1.Win.C1Chart.ChartDataSeries dssup5 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup5.Label = Convert.ToString(dt.Rows[4][yaxis]);
                dssup5.AutoEnumerate = true;
                dssup5.Y.CopyDataIn(sales5);

                C1.Win.C1Chart.ChartDataSeries dssup6 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup6.Label = Convert.ToString(dt.Rows[5][yaxis]);
                dssup6.AutoEnumerate = true;
                dssup6.Y.CopyDataIn(sales6);

                C1.Win.C1Chart.ChartDataSeries dssup7 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup7.Label = Convert.ToString(dt.Rows[6][yaxis]);
                dssup7.AutoEnumerate = true;
                dssup7.Y.CopyDataIn(sales7);

                C1.Win.C1Chart.ChartDataSeries dssup8 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup8.Label = Convert.ToString(dt.Rows[7][yaxis]);
                dssup8.AutoEnumerate = true;
                dssup8.Y.CopyDataIn(sales8);

                C1.Win.C1Chart.ChartDataSeries dssup9 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup9.Label = Convert.ToString(dt.Rows[8][yaxis]);
                dssup9.AutoEnumerate = true;
                dssup9.Y.CopyDataIn(sales9);

                C1.Win.C1Chart.ChartDataSeries dssup10 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup10.Label = Convert.ToString(dt.Rows[9][yaxis]);
                dssup10.AutoEnumerate = true;
                dssup10.Y.CopyDataIn(sales10);

                C1.Win.C1Chart.ChartDataSeries dssup11 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup11.Label = Convert.ToString(dt.Rows[10][yaxis]);
                dssup11.AutoEnumerate = true;
                dssup11.Y.CopyDataIn(sales11);

                C1.Win.C1Chart.ChartDataSeries dssup12 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup12.Label = Convert.ToString(dt.Rows[11][yaxis]);
                dssup12.AutoEnumerate = true;
                dssup12.Y.CopyDataIn(sales12);

                C1.Win.C1Chart.ChartDataSeries dssup13 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup13.Label = Convert.ToString(dt.Rows[12][yaxis]);
                dssup13.AutoEnumerate = true;
                dssup13.Y.CopyDataIn(sales13);

                C1.Win.C1Chart.ChartDataSeries dssup14 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup14.Label = Convert.ToString(dt.Rows[13][yaxis]);
                dssup14.AutoEnumerate = true;
                dssup14.Y.CopyDataIn(sales14);

                C1.Win.C1Chart.ChartDataSeries dssup15 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup15.Label = Convert.ToString(dt.Rows[14][yaxis]);
                dssup15.AutoEnumerate = true;
                dssup15.Y.CopyDataIn(sales15);

                C1.Win.C1Chart.ChartDataSeries dssup16 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup16.Label = Convert.ToString(dt.Rows[15][yaxis]);
                dssup16.AutoEnumerate = true;
                dssup16.Y.CopyDataIn(sales16);

                C1.Win.C1Chart.ChartDataSeries dssup17 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup17.Label = Convert.ToString(dt.Rows[16][yaxis]);
                dssup17.AutoEnumerate = true;
                dssup17.Y.CopyDataIn(sales17);

                C1.Win.C1Chart.ChartDataSeries dssup18 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup18.Label = Convert.ToString(dt.Rows[17][yaxis]);
                dssup18.AutoEnumerate = true;
                dssup18.Y.CopyDataIn(sales18);

                C1.Win.C1Chart.ChartDataSeries dssup19 =
                c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup19.Label = Convert.ToString(dt.Rows[18][yaxis]);
                dssup19.AutoEnumerate = true;
                dssup19.Y.CopyDataIn(sales19);

                C1.Win.C1Chart.ChartDataSeries dssup20 =
               c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup20.Label = Convert.ToString(dt.Rows[19][yaxis]);
                dssup20.AutoEnumerate = true;
                dssup20.Y.CopyDataIn(sales20);

                C1.Win.C1Chart.ChartDataSeries dssup21 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup21.Label = Convert.ToString(dt.Rows[20][yaxis]);
                dssup21.AutoEnumerate = true;
                dssup21.Y.CopyDataIn(sales21);

                C1.Win.C1Chart.ChartDataSeries dssup22 =
              c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup22.Label = Convert.ToString(dt.Rows[21][yaxis]);
                dssup22.AutoEnumerate = true;
                dssup22.Y.CopyDataIn(sales22);

                C1.Win.C1Chart.ChartDataSeries dssup23 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup23.Label = Convert.ToString(dt.Rows[22][yaxis]);
                dssup23.AutoEnumerate = true;
                dssup23.Y.CopyDataIn(sales23);

                C1.Win.C1Chart.ChartDataSeries dssup24 =
          c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup24.Label = Convert.ToString(dt.Rows[23][yaxis]);
                dssup24.AutoEnumerate = true;
                dssup24.Y.CopyDataIn(sales24);

                C1.Win.C1Chart.ChartDataSeries dssup25 =
         c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup25.Label = Convert.ToString(dt.Rows[24][yaxis]);
                dssup25.AutoEnumerate = true;
                dssup25.Y.CopyDataIn(sales25);

                C1.Win.C1Chart.ChartDataSeries dssup26 =
      c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup26.Label = Convert.ToString(dt.Rows[25][yaxis]);
                dssup26.AutoEnumerate = true;
                dssup26.Y.CopyDataIn(sales26);

                C1.Win.C1Chart.ChartDataSeries dssup27 =
     c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup27.Label = Convert.ToString(dt.Rows[26][yaxis]);
                dssup27.AutoEnumerate = true;
                dssup27.Y.CopyDataIn(sales27);

                C1.Win.C1Chart.ChartDataSeries dssup28 =
 c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup28.Label = Convert.ToString(dt.Rows[27][yaxis]);
                dssup28.AutoEnumerate = true;
                dssup28.Y.CopyDataIn(sales28);

                C1.Win.C1Chart.ChartDataSeries dssup29 =
c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup29.Label = Convert.ToString(dt.Rows[28][yaxis]);
                dssup29.AutoEnumerate = true;
                dssup29.Y.CopyDataIn(sales29);

                C1.Win.C1Chart.ChartDataSeries dssup30 =
c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.AddNewSeries();
                dssup30.Label = Convert.ToString(dt.Rows[29][yaxis]);
                dssup30.AutoEnumerate = true;
                dssup30.Y.CopyDataIn(sales30);
            }
        }

        public void fillData(out double[] sales, DataTable dt, int Row,int Length)
        {
            sales = new double[Length];
            int k = 0;
            if (sales.Length > 0)
            {
                if (dt.Rows.Count > Row)
                {
                    for (int j = 1; j < dt.Columns.Count; j++)
                    {
                        if (Convert.ToString(dt.Rows[Row][j]) != "")
                        {
                            sales[k] = Convert.ToDouble(dt.Rows[Row][j]);
                        }
                        else
                        {
                            sales[k] = 0;
                        }
                        k++;
                    }
                }
                else
                {
                    for (int j = 0; j < Length; j++)
                    {
                        sales[j] = 0;
                    }
                }
            }
        }

        public void Num(ProgressBar progressBar1)
        {
            int percent = (int)(((double)progressBar1.Value / (double)progressBar1.Maximum) * 100);
            progressBar1.Refresh();
            progressBar1.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
        }

    }
}
