using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;
using System.Windows.Forms.DataVisualization.Charting;

namespace SWOT_MFG
{
    public partial class FrmFGTargetVsActual : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable SelectData = new DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }
        public FrmFGTargetVsActual()
        {
            InitializeComponent();
        }


        //private void Chart()
        //{
        //    System.Data.DataTable DtData = new System.Data.DataTable();
        //    DataRow DRow = null;
        //    DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));

        //    DataTable DtDataAcc = new DataTable();
        //    DataRow DRows = null;
        //    DataTable DtAllocateAcc = new DataTable();
        //    DtDataAcc.Columns.Add(new DataColumn("BV", typeof(String)));
        //    for (int i = 0; i < ChkListCategory.Items.Count; i++)
        //    {
        //        if (ChkListCategory.GetItemChecked(i))
        //        {
        //            string str = (string)ChkListCategory.Items[i];
                   
        //            string sp = str;
        //            string[] sps;
        //            sps = sp.Split("|".ToCharArray());
        //            string Locationcode = sps[0];
        //            DRows = DtDataAcc.NewRow();
        //            DRows["BV"] = Locationcode;
        //            DtDataAcc.Rows.Add(DRows);
        //            DtAllocateAcc = DtDataAcc;
        //        }
        //        else
        //        {
                    
        //            string str = (string)ChkListCategory.Items[i];
        //        }
        //    }
        //    DataTable Data = new DataTable();
        //    Data = BL.FCSMStkSumm(Cmbmonth.Text, TxtYear.Text, "Chart", DtDataAcc);
        //    System.Data.DataTable dt = new System.Data.DataTable();
          
        //    if (Data.Rows.Count > 0)
        //    {
        //        this.chart1.Series.Clear();
        //        chart1.ChartAreas.Clear();
        //        this.chart1.Titles.Clear();
        //        chart1.ChartAreas.Add("ChartArea1");
        //        chart1.Series.Add("RunningTotal");
        //        chart1.Series.Add("RunningTotal1");
        //        System.Windows.Forms.DataVisualization.Charting.ChartArea CA = chart1.ChartAreas[0];
        //        // chart1.Series.Add("CurrMonth");
        //        //  this.chart1.Titles.Add("PP Price Trend(INR)"+"-" + Year + "" +CmbFromMonth.Text+""+"to"+""+CmbToMonth.Text);
        //        this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Day Wise Schedule Vs Sales for Runners " + " " + Cmbmonth.Text + " - " + TxtYear.Text, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
        //        this.chart1.Palette = ChartColorPalette.Excel;
        //        CA.AxisX.MajorGrid.Enabled = false;
        //        CA.AxisX.MajorTickMark.Enabled = false;
        //        CA.AxisY.MajorGrid.Enabled = false;
        //        CA.AxisY.MajorTickMark.Enabled = false;
        //        CA.BackColor = Color.White;
        //        chart1.BackColor = CA.BackColor;
        //        // chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 1;
        //        chart1.Series["RunningTotal"].IsValueShownAsLabel = false;
        //        chart1.Series["RunningTotal1"].IsValueShownAsLabel = false;
        //        chart1.Series["RunningTotal"].ChartType = SeriesChartType.Point;
        //        chart1.Series["RunningTotal1"].ChartType = SeriesChartType.Line;
        //        // chart1.Series["FinalWeightPrice"].XValueMembe
        //        // chart1.Series["FinalWeightPrice"].
        //       // chart1.Legends.Add(new Legend() { Name = "Legend" });
        //        chart1.Legends[0].Docking = Docking.Right;
        //        chart1.Legends[0].BackColor = Color.LightYellow;
        //        chart1.Legends[0].ForeColor = Color.Maroon;
        //        chart1.Legends[0].Font = new Font("Courier New", 15.0f, FontStyle.Italic);
        //      //  chart1.Legends
        //        chart1.ChartAreas["ChartArea1"].AxisX.Minimum = 1;
        //        chart1.ChartAreas["ChartArea1"].AxisX.Maximum = 31;
        //        chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
        //        chart1.ChartAreas["ChartArea1"].AxisX.Title = "Days";
        //        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Value (Lakhs)";
        //        chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
        //        chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
        //        chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
        //        chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
        //        chart1.Series["RunningTotal"].XValueMember = "num";
        //        chart1.Series["RunningTotal"].YValueMembers = "RunningTotal";
        //        chart1.Series["RunningTotal"].Color = Color.SkyBlue;
        //        chart1.Series["RunningTotal"].LegendText="Sales";
        //        chart1.Series["RunningTotal"].BorderWidth = 1;
        //        chart1.Series["RunningTotal1"].YValueMembers = "RunningTotal1";
        //        chart1.Series["RunningTotal1"].Color = Color.Pink;
        //        chart1.Series["RunningTotal1"].BorderWidth = 1;
        //        chart1.Series["RunningTotal1"].LegendText = "Schedule";
              
        //        chart1.DataSource = Data;
        //        chart1.DataBind();
        //        if (Data.Rows.Count > 0)
        //        {
        //            for (int i = 0; i < Data.Rows.Count; i++)
        //            {
        //                chart1.Series[0].Points[i]["Exploded"] = "true";
        //            }
        //        }
        //        // FillMonthly(Data, Year);
        //    }
        //    else
        //    {
        //        chart1.Update();
        //        chart1.Series[0].Points.Clear();
        //        MessageBox.Show("No Data's Found", SW.strCompanyName);
        //        GrdSummary.Rows = 1;
        //    }
        //}

        private void BtnAction_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            DataTable dt4 = new DataTable();
            DataTable dt5 = new DataTable();
            String BVV = "";
            String Cnt="1";
            DataTable DtDataAcc = new DataTable();
            DataRow DRows = null;
            DataTable DtAllocateAcc = new DataTable();
            DtDataAcc.Columns.Add(new DataColumn("BV", typeof(String)));

            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                if (ChkListCategory.GetItemChecked(i))
                {
                    string str = (string)ChkListCategory.Items[i];
                    BVV = BVV + "  , "+str;
                    string sp = str;
                    string[] sps;
                    sps = sp.Split("|".ToCharArray());
                    string Locationcode = sps[0];
                    DRows = DtDataAcc.NewRow();
                    DRows["BV"] = Locationcode;
                    DtDataAcc.Rows.Add(DRows);
                    DtAllocateAcc = DtDataAcc;
                }
                else
                {
                    Cnt = "0";
                    string str = (string)ChkListCategory.Items[i];
                }
            }
            String WorkingDays = "0"; String WorkedDays = "0"; String BalanceDays = "0";
            dt2 = BL.SchInvStatus(Cmbmonth.Text, TxtYear.Text, "Days", DtDataAcc, (Cmbmonth.SelectedIndex + 1).ToString());
            if (dt2.Rows.Count > 0)
            {
                lblWorkingDays.Text = dt2.Rows[0]["TotalWorkingDays"].ToString();
                lblWorkedDays.Text = dt2.Rows[0]["TotalWorkedDays"].ToString();
                lblBalanceDays.Text = dt2.Rows[0]["BalanceDays"].ToString();
                WorkingDays = dt2.Rows[0]["TotalWorkingDays"].ToString();
                WorkedDays = dt2.Rows[0]["TotalWorkedDays"].ToString();
                BalanceDays = dt2.Rows[0]["BalanceDays"].ToString();
            }


            dt = BL.SchInvStatus(Cmbmonth.Text, TxtYear.Text, "Data", DtDataAcc, (Cmbmonth.SelectedIndex + 1).ToString());
            //dt1 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ReasonData");
            //dt2 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "ReasonPart");
            GrdSummary.AllowMerging = AllowMergingEnum.Free;
            GrdSummary.Rows = 2;
            GrdSummary.FixedRows = 2;
            GrdSummary.set_RowHeight(1, 50);
         
       
            GrdSummary.Cols= 13;          

            GrdSummary[0, 0] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 0] = "SL No";

            GrdSummary[0, 1] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 1] = "Item Code";

            GrdSummary[0, 2] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 2] = "Customer PartNo";

            GrdSummary[0, 3] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 3] = "Item Name";

            GrdSummary[0, 4] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 4] = "Sub Group";

            GrdSummary[0, 5] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 5] = "Schedule Qty";

            GrdSummary[0, 6] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 6] = "Intital RPD";

            GrdSummary[0, 7] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 7] = "Cumulative demand as on today";

            GrdSummary[0, 8] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 8] = "Invoice Quantity";

            GrdSummary[0, 9] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 9] = "% Hit Ratio";

            GrdSummary[0, 10] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 10] = "Pending";

            GrdSummary[0, 11] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 11] = "Current RPD";

            GrdSummary[0, 12] = "FG Status Summary   " + Cmbmonth.Text + " - " + TxtYear.Text;
            GrdSummary[1, 12] = "Stock Avialable";   
 
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 0] = j + 1;
                    GrdSummary[GrdSummary.Rows - 1, 1] = dt.Rows[j]["PartCode"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 2] = dt.Rows[j]["CustomerPartNo"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 3] = dt.Rows[j]["ItemName"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 4] = dt.Rows[j]["SubGroup"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 5] = dt.Rows[j]["Qty"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 6] = (Convert.ToDouble(dt.Rows[j]["Qty"].ToString()) / Convert.ToDouble(WorkingDays)).ToString("F0");
                    GrdSummary[GrdSummary.Rows - 1, 7] = (Convert.ToDouble(WorkedDays) * Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, 6])).ToString("F0"); //dt.Rows[j]["InvoiceQty"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 8] = dt.Rows[j]["InvoiceQty"].ToString();
                    if (Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, 7]) > 0)
                    {
                        GrdSummary[GrdSummary.Rows - 1, 9] = Math.Round((((Convert.ToDouble(dt.Rows[j]["InvoiceQty"].ToString())) / (Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, 7])))  *100),0).ToString("F2");
                    }
                    else
                    {
                        GrdSummary[GrdSummary.Rows - 1, 9] = "0";
                    }
                    GrdSummary[GrdSummary.Rows - 1, 10] = (Convert.ToDouble(dt.Rows[j]["Qty"].ToString()) - Convert.ToDouble(dt.Rows[j]["InvoiceQty"].ToString())).ToString("F0");
                    if (Convert.ToDouble(BalanceDays) > 0)
                    {
                        GrdSummary[GrdSummary.Rows - 1, 11] = Math.Round((Convert.ToDouble(GrdSummary[GrdSummary.Rows - 1, 10]) / Convert.ToDouble(BalanceDays)), 0).ToString("F0");
                    }
                    else
                    {
                        GrdSummary[GrdSummary.Rows - 1, 11] = "0";
                    }
                    GrdSummary[GrdSummary.Rows - 1, 12] = dt.Rows[j]["StockQty"].ToString();             
                
                 
                }
            }

            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 1, GrdSummary.Rows - 1, 4, Color.LightSteelBlue);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 5, GrdSummary.Rows - 1, 5, Color.LightYellow);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 6, GrdSummary.Rows - 1, 7, Color.LightPink);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 8, GrdSummary.Rows - 1, 8, Color.LightGreen);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 9, GrdSummary.Rows - 1, 11, Color.LavenderBlush);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 12, GrdSummary.Rows - 1, 12, Color.LightCoral);

            GrdSummary.set_ColWidth(0, 50);
            GrdSummary.set_ColWidth(1, 100);
            GrdSummary.set_ColWidth(3, 100);
            GrdSummary.set_ColWidth(4, 100);
            GrdSummary.set_ColWidth(5, 80); 
            GrdSummary.set_ColWidth(6, 80);
            GrdSummary.set_ColWidth(7, 80);
            GrdSummary.set_ColWidth(8, 70);
            GrdSummary.set_ColWidth(9, 70);
            GrdSummary.set_ColWidth(10, 70);
            GrdSummary.set_ColWidth(11, 70);
            GrdSummary.set_ColWidth(12, 70);  
      
            GrdSummary.set_MergeRow(0, true);            
            GrdSummary.set_MergeRow(1, true);
           
       
            GrdSummary.set_MergeCol(0, true);
            GrdSummary.set_MergeCol(1, true);
            GrdSummary.set_MergeCol(2, true);
            GrdSummary.set_MergeCol(3, true);
            GrdSummary.set_MergeCol(4, true);
            GrdSummary.set_MergeCol(5, true);
            GrdSummary.set_MergeCol(6, true);   
            GrdSummary.set_MergeCol(7, true);   
            GrdSummary.set_MergeCol(8, true);   
            GrdSummary.set_MergeCol(9, true);   
            GrdSummary.set_MergeCol(10, true);
          
            //Chart();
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

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }

        private void FrmInventoryStdRunner_Load(object sender, EventArgs e)
        {
            CategoryList();
            ChkCategoryAll.Checked = true;
        }

        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SchInvStatus(Cmbmonth.Text, TxtYear.Text, "Location", DtTmp,"");
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["LocationCode"].ToString());
                }
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {            
            PrintDocument pd = GrdSummary.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            System.Drawing.Printing.Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            
            GrdSummary.PrintGrid("Schedule Vs Invoice",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPageWidth);
            //this.chart1.Printing.PrintPreview();
        }



    }
}
