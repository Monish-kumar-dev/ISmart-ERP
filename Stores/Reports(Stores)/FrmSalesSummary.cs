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
using System.Globalization;
using C1.Win.C1Chart;


namespace SWOT_MFG
{
    public partial class FrmSalesSummary : Form
    {
        string CurrentData = "";
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        StackedBarChart SBC = new StackedBarChart();
        String HeadSchMonth = "", HeadCustomerCode = "", HeadPartCode = "";

        public FrmSalesSummary()
        {
            InitializeComponent();
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "CustCode":
                        //SW.SWComSearch("Marketcallsearch1", "SALESSUMMARYCUSTCODE", "CustCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPartCode.Text, "", "", "", "", "", "");
                        System.Data.DataTable DtData = new System.Data.DataTable();
                        DataRow DRow = null;
                        DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));

                        foreach (var item in listBox1.CheckedItems)
                        {
                            var row = (item as DataRowView).Row;
                            DRow = DtData.NewRow();
                            DRow["AccYear"] = row["AccYear"];
                            DtData.Rows.Add(DRow);
                        }

                        DataSet DS = new DataSet();
                        DS.Tables.Add(DtData);
                        string XML = DS.GetXml();

                        SW.SWComSearch("MarketingCallsearch", "SALESSUMMARYCUSTCODE", "CustCode", "", "", "", "", "", "", "", "", XML);
                        break;

                    case "PartCode":
                        System.Data.DataTable DtData1 = new System.Data.DataTable();
                        DataRow DRow1 = null;
                        DtData1.Columns.Add(new DataColumn("AccYear", typeof(string)));

                        foreach (var item in listBox1.CheckedItems)
                        {
                            var row = (item as DataRowView).Row;
                            DRow1 = DtData1.NewRow();
                            DRow1["AccYear"] = row["AccYear"];
                            DtData1.Rows.Add(DRow1);
                        }

                        DataSet DS1 = new DataSet();
                        DS1.Tables.Add(DtData1);
                        string XML1 = DS1.GetXml();

                        SW.SWComSearch("MarketingCallsearch", "SALESSUMMARYPARTCODE", "PartCode", TxtCustCode.Text, "", "", "", "", "", "", "", XML1);
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CustCode":
                    TxtCustCode.Text = FrmViewNew.ListSubVar;
                    txtcust.Text = FrmViewNew.listvar;
                    break;

                case "PartCode":
                    TxtPartCode.Text = FrmViewNew.ListSubVar;
                    txtPartName.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void Process(string RepType, string Level)
        {
            DataTable Data = new DataTable();
            DataTable DtAllocate = new DataTable();
            this.GrdSummary.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            //if (TxtMonth.Text != "")
            //{
            //    HeadSchMonth = TxtMonth.Text;
            //}
            if (txtcust.Text != "")
            {
                HeadCustomerCode = txtcust.Text;
            }
            if (txtPartName.Text != "")
            {
                HeadPartCode = txtPartName.Text;
            }

            Data = BL.SelectSalesSummaryy(TxtLocationCode.Text, HeadCustomerCode, HeadPartCode, MdlAuto.StrAccYear, HeadSchMonth, "", "Process", Level, "");

            if (Data.Rows.Count > 0)
            {
                GrdSummary.Rows.Fixed = 1;
                GrdSummary.DataSource = Data;
                C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                cc1.BackColor = Color.Pink;
                cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
            }
        }

        private void FrmScheduleSummary_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }

            DataTable Data1 = BL.SelectSalesSummaryy("", "", "", "", "", "", "Year", "", "");
            listBox1.DataSource = Data1;
            listBox1.DisplayMember = "AccYear";
            listBox1.ValueMember = "AccYear";
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                Callsearch("CustCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                FrmV.Show(this);
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtcust.Clear();
                    TxtCustCode.Clear();
                }
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                Callsearch("PartCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                FrmV.Show(this);
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtPartCode.Clear();
                    txtPartName.Clear();
                }
            //}
            //else
            //{
            //    MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            //}
        }

        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 1; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y) + "";
                }
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SalesSummaryy");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            System.Data.DataTable DtData = new System.Data.DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));

            foreach (var item in listBox1.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow = DtData.NewRow();
                DRow["AccYear"] = row["AccYear"];
                DtData.Rows.Add(DRow);
            }

            DataSet DS = new DataSet();
            DS.Tables.Add(DtData);
            string XML = DS.GetXml();

            if (DtData.Rows.Count == 0)
            {
                MessageBox.Show("Choose Atleast One Year");
                return;
            }

            DataTable dt = new DataTable();
            if (DtData.Rows.Count > 0)
            {
                dt = BL.SelectSalesSummaryy("", TxtCustCode.Text, TxtPartCode.Text, "", "", "", "DynamicYear", "", XML);
            }
            else
            {
                dt = BL.SelectSalesSummaryy("", TxtCustCode.Text, TxtPartCode.Text, "", "", "", "DynamicYear", "", "");
            }

            c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.Clear();
            c1ChartSuppCredit.Header.Text = "Sales Summary";
            c1ChartSuppCredit.Header.Style.Font = new Font("Arial", 10, FontStyle.Bold);
            string Range = "";
            string[] items = new string[dt.Rows.Count];
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                if (i == 0)
                {
                    Range += "[" + Convert.ToString(dt.Rows[i]["SalesMonth"]) + "]";
                }
                else
                {
                    Range += ",[" + Convert.ToString(dt.Rows[i]["SalesMonth"]) + "]";
                }

                items[i] = Convert.ToString(dt.Rows[i]["SalesMonth"]);
            }

            if (DtData.Rows.Count == 1)
            {
                dt = BL.SelectSalesSummaryy("", TxtCustCode.Text, TxtPartCode.Text, "", "", "", "Dynamic", Range, XML);
            }
            else
            {
                dt = BL.SelectSalesSummaryy("", TxtCustCode.Text, TxtPartCode.Text, "", "", "", "Dynamic", Range, XML);
            }

            if (dt.Rows.Count > 0)
            {
                SBC.StackedSeries(c1ChartSuppCredit, dt, "SalesMonth", "CustomerName", items, progressBar1);

                // Set chart type
                c1ChartSuppCredit.ChartGroups[0].ChartType =
                C1.Win.C1Chart.Chart2DTypeEnum.Bar;
                c1ChartSuppCredit.ChartGroups[0].Stacked = true;
                // Set y

                c1ChartSuppCredit.ChartArea.AxisY.Min = 0;

                c1ChartSuppCredit.Legend.Visible = false;
                //// Remove the Axes caption
                c1ChartSuppCredit.ChartArea.AxisX.Text = "Sales Month";
                c1ChartSuppCredit.ChartArea.AxisY.Text = "Sales Value";

                //C1.Win.C1Chart.Label label;
                //C1.Win.C1Chart.Label label1;
                //for (int i = 0; i < items.Length; i++)
                //{
                //    label = new C1.Win.C1Chart.Label();
                //    label = c1ChartSuppCredit.ChartLabels.LabelsCollection.AddNewLabel();
                //    label.AttachMethod = AttachMethodEnum.DataIndex;
                //    label.AttachMethodData.GroupIndex = 0;
                //    label.AttachMethodData.SeriesIndex = c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.Count - 1;
                //    label.AttachMethodData.PointIndex = i;

                //    for (int j = 0; j < c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList.Count; j++)
                //    {
                //        double sum1 = 0;
                //        label1 = new C1.Win.C1Chart.Label();
                //        label1 = c1ChartSuppCredit.ChartLabels.LabelsCollection.AddNewLabel();
                //        label1.Style.Font = new Font("Arial", 8, FontStyle.Bold);
                //        label1.AttachMethod = AttachMethodEnum.DataIndex;
                //        label1.AttachMethodData.GroupIndex = 0;
                //        label1.AttachMethodData.SeriesIndex = j;
                //        label1.AttachMethodData.PointIndex = i;
                //        if (c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList[j].Y[i] != null)
                //            sum1 += Convert.ToDouble(c1ChartSuppCredit.ChartGroups[0].ChartData.SeriesList[j].Y[i]);
                //        label1.Text = sum1.ToString();
                //        if (sum1 > 0)
                //        {
                //            label1.Visible = true;
                //        }
                //        else
                //        {
                //            label1.Visible = false;
                //        }
                //    }
                //}
            }
            else
            {
                c1ChartSuppCredit.DataSource = null;
                GrdSummary.Rows.Count = 1;
                GrdSummary.AutoSizeCols();
            }

            string RepType = "";
            CurrentData = "Month";
            HeadSchMonth = HeadCustomerCode = HeadPartCode = "";
            DataTable Data = new DataTable();
            DataTable DtAllocate = new DataTable();
            this.GrdSummary.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            //if (TxtMonth.Text != "")
            //{
            //    HeadSchMonth = TxtMonth.Text;
            //}
            if (txtcust.Text != "")
            {
                HeadCustomerCode = TxtCustCode.Text;
            }
            if (txtPartName.Text != "")
            {
                HeadPartCode = txtPartName.Text;
            }

            Data = BL.SelectSalesSummaryy(TxtLocationCode.Text, HeadCustomerCode, HeadPartCode, MdlAuto.StrAccYear, HeadSchMonth, "", "Process", CurrentData, XML);

            if (Data.Rows.Count > 0)
            {
                GrdSummary.Rows.Fixed = 1;
                GrdSummary.DataSource = Data;
                //C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                //cc1.BackColor = Color.Pink;
                //cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                //this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            //TxtYear.Clear();
            TxtCustCode.Clear();
            txtcust.Clear();
            //TxtMonth.Clear();
            TxtPartCode.Clear();
            HeadSchMonth = "";
            HeadCustomerCode = "";
            HeadPartCode = "";
            GrdSummary.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void BtnView_Click(object sender, EventArgs e)
        {
            c1ChartSuppCredit.Visible = false;
            groupBox3.BringToFront();
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            c1ChartSuppCredit.Visible = true;
            groupBox3.SendToBack();
        }

        private void FrmSalesSummary_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }

        }

        private void button4_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

    }
}