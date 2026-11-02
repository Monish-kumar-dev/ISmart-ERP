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
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class QuantityMIS : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String MonthCount;

        public QuantityMIS()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code  Should Not be Empty", SW.strCompanyName);
                    return;
                }

                if (CmbType.Text == "")
                {
                    MessageBox.Show("Type Should Not be Empty", SW.strCompanyName);
                    return;
                }
               

                DataTable dt = new DataTable();

                dt = BL.SelectQuantity(TxtItemCode.Text, TxtCustCode.Text, TxtLocCode.Text, TxtFromDt.Text, TxtToDt.Text, "BtnProcess");


                String Date1 = Convert.ToString(TxtFromDt.Text).Substring(6, 4);
                String Date2 = Convert.ToString(TxtToDt.Text).Substring(6, 4);

                if (dt.Rows.Count > 0)
                {
                    if (CmbType.Text == "Quantity Wise")
                    {

                        this.chart1.Series.Clear();
                        chart1.ChartAreas.Clear();
                        this.chart1.Titles.Clear();
                        chart1.ChartAreas.Add("ChartArea1");
                        chart1.Series.Add("Quantity");


                        ChartArea CA = chart1.ChartAreas[0];

                        if (Date1 != Date2)
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1 + "-" + Date2, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }
                        else
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }

                        this.chart1.Palette = ChartColorPalette.Excel;
                        CA.AxisX.MajorGrid.Enabled = false;
                        CA.AxisX.MajorTickMark.Enabled = false;
                        CA.AxisY.MajorGrid.Enabled = false;
                        CA.AxisY.MajorTickMark.Enabled = false;
                        CA.BackColor = Color.White;
                        chart1.BackColor = CA.BackColor;
                        chart1.Series["Quantity"].IsValueShownAsLabel = true;
                        chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;

                        chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;

                        chart1.ChartAreas["ChartArea1"].AxisX.IsStartedFromZero = false;

                        chart1.ChartAreas["ChartArea1"].AxisX.Title = "Month Name";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Quantity";
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);



                        chart1.Series["Quantity"].ChartType = SeriesChartType.Line;

                        chart1.Series["Quantity"].XValueMember = "MonthNameOne";
                        chart1.Series["Quantity"].YValueMembers = "Quantity";
                        chart1.Series["Quantity"].Color = Color.SkyBlue;
                        chart1.Series["Quantity"].BorderWidth = 3;

                        chart1.DataSource = dt;
                        chart1.DataBind();

                    }

                    else if (CmbType.Text == "Value Wise")
                    {
                        this.chart1.Series.Clear();
                        chart1.ChartAreas.Clear();
                        this.chart1.Titles.Clear();
                        chart1.ChartAreas.Add("ChartArea1");
                        chart1.Series.Add("Value");


                        ChartArea CA = chart1.ChartAreas[0];
                        if (Date1 != Date2)
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1 + "-" + Date2, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }
                        else
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }
                        this.chart1.Palette = ChartColorPalette.Excel;
                        CA.AxisX.MajorGrid.Enabled = false;
                        CA.AxisX.MajorTickMark.Enabled = false;
                        CA.AxisY.MajorGrid.Enabled = false;
                        CA.AxisY.MajorTickMark.Enabled = false;
                        CA.BackColor = Color.White;
                        chart1.BackColor = CA.BackColor;
                        chart1.Series["Value"].IsValueShownAsLabel = true;
                        chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;
                        chart1.Series["Value"].ChartType = SeriesChartType.Column;
                        chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;

                        chart1.ChartAreas["ChartArea1"].AxisY.IsStartedFromZero = true;
                        chart1.ChartAreas["ChartArea1"].AxisX.Title = "Month Name";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Value";
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);



                        chart1.Series["Value"].ChartType = SeriesChartType.Line;

                        chart1.Series["Value"].XValueMember = "MonthNameOne";
                        chart1.Series["Value"].YValueMembers = "Value";
                        chart1.Series["Value"].Color = Color.SkyBlue;
                        chart1.Series["Value"].BorderWidth = 3;

                        chart1.DataSource = dt;
                        chart1.DataBind();

                    }

                    else if (CmbType.Text == "Quantity & Value")
                    {
                        this.chart1.Series.Clear();
                        chart1.ChartAreas.Clear();
                        this.chart1.Titles.Clear();
                        chart1.ChartAreas.Add("ChartArea1");
                        chart1.Series.Add("Quantity");
                        chart1.Series.Add("Value");


                        ChartArea CA = chart1.ChartAreas[0];
                        if (Date1 != Date2)
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1 + "-" + Date2, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }
                        else
                        {
                            this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Sales Analysis" + " " + Date1, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Blue));
                        }
                        this.chart1.Palette = ChartColorPalette.Excel;
                        CA.AxisX.MajorGrid.Enabled = false;
                        CA.AxisX.MajorTickMark.Enabled = false;
                        CA.AxisY.MajorGrid.Enabled = false;
                        CA.AxisY.MajorTickMark.Enabled = false;
                        CA.BackColor = Color.White;
                        chart1.BackColor = CA.BackColor;
                        chart1.Series["Quantity"].IsValueShownAsLabel = true;
                        chart1.Series["Value"].IsValueShownAsLabel = true;
                        chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;

                        chart1.Series["Quantity"].ChartType = SeriesChartType.Column;
                        chart1.Series["Value"].ChartType = SeriesChartType.Column;

                        chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                        chart1.ChartAreas["ChartArea1"].AxisX.Title = "Month Name";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Quantity and Value";
                        chart1.ChartAreas["ChartArea1"].AxisY.IsStartedFromZero = true;
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                        chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                        chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);



                        chart1.Series["Quantity"].ChartType = SeriesChartType.Line;
                        chart1.Series["Value"].ChartType = SeriesChartType.Line;

                        chart1.Series["Quantity"].XValueMember = "MonthNameOne";
                        chart1.Series["Quantity"].YValueMembers = "Quantity";
                        chart1.Series["Value"].YValueMembers = "Value";
                        chart1.Series["Quantity"].Color = Color.Red;
                        chart1.Series["Quantity"].BorderWidth = 3;
                        chart1.Series["Value"].Color = Color.LightGreen;
                        chart1.Series["Value"].BorderWidth = 3;

                        chart1.DataSource = dt;
                        chart1.DataBind();

                    }

                }
                else
                {
                    MessageBox.Show("There is no Records Found", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    chart1.Series.Clear();
                    return;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void CallSearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":
                        SW.SWComSearch("MarketingCallsearch", "QUANTITYMISPART", "ItemCode", TxtLocCode.Text, TxtCustCode.Text, TxtFromDt.Text, TxtToDt.Text, "", "", "", "", "");
                        break;

                    case "CustomerCode":
                        SW.SWComSearch("MarketingCallsearch", "QUANTITYMISCUST", "CustomerCode", TxtLocCode.Text, TxtItemCode.Text, TxtFromDt.Text, TxtToDt.Text, "", "", "", "", "");
                        break;

                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "QUANTITYMISLOC", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "CustomerCode":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "QuantityMIS");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                    FrmV.ShowDialog(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("CustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "QuantityMIS");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("CustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                    FrmV.ShowDialog(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    CallSearch("CustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxtToDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDt.Text), Convert.ToDateTime(TxtFromDt.Text), "ToDate") == false)
                        {
                            TxtFromDt.Text = "";
                            TxtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDt.Text != "")
                {
                    if (TxtFromDt.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxtToDt.Text), "From Date") == false)
                        {
                            TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDt.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            chart1.Series.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            Cmbfrom.SelectedIndex = -1;
            CmbTo.SelectedIndex = -1;
            TxtAccYr.Clear();
            TxtLocName.Clear();
            TxtLocCode.Clear();
            CmbType.SelectedIndex = -1;
            CmbYear.SelectedIndex = -1;

            TxtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            
        }

        private void Cmbfrom_SelectedIndexChanged(object sender, EventArgs e)
        {
 
        }

        private void QuantityMIS_Load(object sender, EventArgs e)
        {
            TxtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new FrmViewNew(this, "QuantityMIS");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        CallSearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    CallSearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuantityMIS");
                    FrmV.ShowDialog(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnNewPrint_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Image (*.png)|*.png";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                this.chart1.SaveImage(sfd.FileName, ChartImageFormat.Png);
            }
          
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFromDt);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }




        }

        private void TxtToDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtToDt);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }




        }


    }
}
