using System.Collections.Generic;
using System.ComponentModel;
using System;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using SWOT_MFG;
using System.Windows.Forms.DataVisualization.Charting;


namespace SWOT_MFG
{
    public partial class FrmInvoiceItemGraph : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        string str = "";
        Point? prevPosition = null; 
         ToolTip tooltip = new ToolTip();  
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
        public FrmInvoiceItemGraph()
        {
            InitializeComponent();
        }
        private void txtRMCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SuppNAme");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRMCode_Enter(object sender, EventArgs e)
        {
           
        }

        private void txtRMCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SuppNAme");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                if (e.KeyCode == Keys.Back)
                {
                    txtRMCode.Clear();
                }
            }
        }

        private void txtRMCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SuppNAme");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.ShowDialog(this);
                e.Handled = true;
                //CodeGen();
            }
            else if (e.KeyChar == (int)Keys.Back)
            {
                txtRMCode.Clear();
            }
            e.Handled = true;
        }

        private void txtRMCode_KeyUp(object sender, KeyEventArgs e)
        {
        }

        private void txtRMCode_Leave(object sender, EventArgs e)
        {
           
        }

        private void txtRMName_DoubleClick(object sender, EventArgs e)
        {
          
        }

        private void txtRMName_Enter(object sender, EventArgs e)
        {
         
        }

        private void txtRMName_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void txtRMName_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void txtRMName_KeyUp(object sender, KeyEventArgs e)
        {
        }

        private void txtRMName_Leave(object sender, EventArgs e)
        {
           
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "SuppNAme":
                    string str1 = "";
                    if (TxtCustCode.Text != "")
                    {
                         str1 = "Select Partcode,partname from( Select Partcode,partname,Sum(Qty) Quantity,SUM(Amount) as Amount,b.AccYear from tbl_invoicedt1 a,tbl_invoicehd1  b where a.InvoiceNo=b.invoiceno and b.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' and b.CustomerCode='" + TxtCustCode.Text + "' Group by Partcode,partname,b.AccYear) as a where a.AccYear='" + MdlAuto.StrAccYear + "'";
                       // SW.SWComSearch(str1, "SuppNAme", "a.Partcode", "a.partname", this, "", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                
                    }
                    else
                    {
                         str1 = "Select Partcode,partname from( Select Partcode,partname,Sum(Qty) Quantity,SUM(Amount) as Amount,b.AccYear from tbl_invoicedt1 a,tbl_invoicehd1  b where a.InvoiceNo=b.invoiceno and b.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' Group by Partcode,partname,b.AccYear) as a where a.AccYear='" + MdlAuto.StrAccYear + "'";
                      //  SW.SWComSearch(str1, "SuppNAme", "a.Partcode", "a.partname", this, "", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                
                    }
                    SW.SWComSearch(str1, "SuppNAme", "a.Partcode", "a.partname", this, "where", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Customer":
                    if (txtRMCode.Text != "")
                    {
                        string str2 = "Select Distinct	CustomerCode,CustomerName from tbl_invoicehd1 a,tbl_invoicedt1 b where a.InvoiceNo=b.InvoiceNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' and b.Partcode='" + txtRMCode.Text + "' ";
                        SW.SWComSearch(str2, "Customer", "CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                    }
                    else
                    {
                        string str2 = "Select Distinct	CustomerCode,CustomerName from tbl_invoicehd1 a,tbl_invoicedt1 b where a.InvoiceNo=b.InvoiceNo and a.AccYear='" + MdlAuto.StrAccYear + "' and a.InvoiceDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "' ";
                        SW.SWComSearch(str2, "Customer", "CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      
                    }
                    break;
            }
        }
        

        private void RMPriceChart_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
          
            //CmpYear.SelectedIndex = 2;
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SuppNAme":
                    txtRMCode.Text = FrmView.listvar;
                    txtRMName.Text = FrmView.ListSubVar;
                    break;

                case "Customer":                    
                    TxtCustCode.Text = FrmView.listvar;
                    TxtCustName.Text = FrmView.ListSubVar;
                    break;
            }
        }
        public void SWRowHeaderNocomp(C1.Win.C1FlexGrid.C1FlexGrid gv)
        {
            if (gv.Rows.Count != 0)
            {
                for (int y = 0; y < gv.Rows.Count - 1; y++)
                {
                    gv[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                    
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            txtRMCode.Clear();
            txtRMName.Clear();          
            GrdSummary.DataSource = null;
            chart1.Update();
            chart1.Series[0].Points.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Image (*.png)|*.png";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                this.chart1.SaveImage(sfd.FileName, ChartImageFormat.Png);
                //this.chart2.SaveImage(sfd.FileName, ChartImageFormat.Png);
            }

            SaveFileDialog sfd2 = new SaveFileDialog();
            sfd2.Filter = "Excel (*.xls)|*.xls";

            if (sfd2.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd2.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd2.FileName);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
           
            if (CmpYear.Text != "")
            {
                if (ChkMonth.Checked == false)
                {
                    if (CmpYear.Text == "Based on Quantity")
                    {
                        Quantity();
                    }
                    else if (CmpYear.Text == "Based on Value")
                    {
                        Value();
                    }
                }
                else if (ChkMonth.Checked == true)
                {
                    if (txtRMCode.Text == "")
                    {
                        MessageBox.Show("ItemCode Should not Empty");
                        return;
                    }
                    if (CmpYear.Text == "Based on Quantity")
                    {
                        QuantityMonth();
                    }
                    else if (CmpYear.Text == "Based on Value")
                    {
                        ValueMonth();
                    }
                }
            }
            else
            {
                MessageBox.Show("Choose The Type");
            }
           
            
        }

        private void RMPrice1_Load(object sender, EventArgs e)
        {
            ChkMonth.Checked = true;
            ChkMonth.Checked = false;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void ChkMonthly_CheckedChanged(object sender, EventArgs e)
        {
           
        }

        private void ChkAnnually_CheckedChanged(object sender, EventArgs e)
        {

        }



        private void Quantity()
        {
            try
            {

                System.Data.DataTable DtData = new System.Data.DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));   
                DataSet Data = new DataSet();
                Data = BL.InvoiceItemChartReport(txtRMCode.Text, MdlAuto.StrAccYear, "InvoiceItemQty", TxtFrom.Text, TxtTo.Text, TxtCustCode.Text);
                DataTable dt = new DataTable();
                dt = Data.Tables[1];
                if (Data.Tables[0].Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Quantity");
                    ChartArea CA = chart1.ChartAreas[0];
               
                    // chart1.Series.Add("CurrMonth");
                  //  this.chart1.Titles.Add("PP Price Trend(INR)"+"-" + Year + "" +CmbFromMonth.Text+""+"to"+""+CmbToMonth.Text);
                    this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Invoice Item Report" + " " + MdlAuto.StrAccYear, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
                    this.chart1.Palette = ChartColorPalette.Excel;
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                  //  chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 1;
                    chart1.Series["Quantity"].IsValueShownAsLabel = false;

                    chart1.Series["Quantity"].ChartType = SeriesChartType.Column;
                //   chart1.Series["FinalWeightPrice"].XValueMembe
                   // chart1.Series["FinalWeightPrice"].
                    // chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Part Code";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Qty";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.Series["Quantity"].XValueMember = "Itemname";
                    chart1.Series["Quantity"].YValueMembers = "Quantity";
                    chart1.Series["Quantity"].Color = Color.SkyBlue;
                    chart1.Series["Quantity"].BorderWidth = 3; 

                    chart1.DataSource = Data;
                    chart1.DataBind();
                    if (Data.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Data.Tables[0].Rows.Count; i++)
                        {
                            chart1.Series[0].Points[i]["Exploded"] = "true";
                        }
                    }
                   // FillMonthly(Data, Year);
                }
                else
                {
                    
                    chart1.Update();
                    chart1.Series[0].Points.Clear();
                    MessageBox.Show("No Data's Found",SW.strCompanyName);
                    GrdSummary.Rows = 1;
                }
                if (Data.Tables[1].Rows.Count > 0)
                {
                    GrdSummary.Rows = 1;
                    GrdSummary[0, 0] = "S.No";
                    GrdSummary[0, 1] = "Part Code";
                    GrdSummary[0, 2] = "Part Name";
                    GrdSummary[0, 3] = "Quantity";
                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;


                    double Total = 0.00, ForeCastTotal = 0.00;
                    int count = 1;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                        GrdSummary[i + 1, 1] = Data.Tables[1].Rows[i]["PartCode"];
                        GrdSummary[i + 1, 2] = Data.Tables[1].Rows[i]["ItemName"];
                        GrdSummary[i + 1, 3] = Data.Tables[1].Rows[i]["Quantity"];
                        Total = Total + Convert.ToDouble(Data.Tables[1].Rows[i]["Quantity"]);
                    }
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows- 1, 2] ="TOTAL";
                    GrdSummary[GrdSummary.Rows - 1, 3] = Total.ToString();
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.Font = new System.Drawing.Font("Arial", 10, FontStyle.Bold);
                    cc1.BackColor = Color.LightGray;
               
                    SW.SWRowHeaderNocomp(GrdSummary);
                    //GrdSummary.Cols.Count = GrdSummary.Cols.Count + 10;
                    //GrdSummary.Rows.Count = GrdSummary.Rows.Count + 15;
                    //GrdSummary.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Value()
        {
            try
            {
                DataSet Data = new DataSet();
               Data = BL.InvoiceItemChartReport(txtRMCode.Text, MdlAuto.StrAccYear, "InvoiceItemAmount", TxtFrom.Text, TxtTo.Text,TxtCustCode.Text);
                DataTable dt = new DataTable();
                dt = Data.Tables[1];
                //  Data = BL.RMPriceChart(txtRMCode.Text, From, To, "Overall", Year);
                if (Data.Tables[0].Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Amount");
                    ChartArea CA = chart1.ChartAreas[0];

                    // chart1.Series.Add("CurrMonth");
                    //  this.chart1.Titles.Add("PP Price Trend(INR)"+"-" + Year + "" +CmbFromMonth.Text+""+"to"+""+CmbToMonth.Text);
                    this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Invoice Item Report" + " " + MdlAuto.StrAccYear, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
                    this.chart1.Palette = ChartColorPalette.Excel;
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                    //  chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 1;
                    chart1.Series["Amount"].IsValueShownAsLabel = false;

                    chart1.Series["Amount"].ChartType = SeriesChartType.Column;
                    //   chart1.Series["FinalWeightPrice"].XValueMembe
                    // chart1.Series["FinalWeightPrice"].
                    // chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Part Code";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "RS";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.Series["Amount"].XValueMember = "ItemName";
                    chart1.Series["Amount"].YValueMembers = "Amount";
                    chart1.Series["Amount"].Color = Color.DeepSkyBlue;
                    chart1.Series["Amount"].BorderWidth = 3;

                    chart1.DataSource = Data;
                    chart1.DataBind();
                    if (Data.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Data.Tables[0].Rows.Count; i++)
                        {
                            chart1.Series[0].Points[i]["Exploded"] = "true";
                        }
                    }
                    // FillMonthly(Data, Year);
                }
                else
                {

                    chart1.Update();
                    chart1.Series[0].Points.Clear();
                    MessageBox.Show("No Data's Found", SW.strCompanyName);
                    GrdSummary.Rows = 1;
                }
                if (Data.Tables[1].Rows.Count > 0)
                {
                    GrdSummary.Rows = 1;
                    GrdSummary[0, 0] = "S.No";
                    GrdSummary[0, 1] = "Part Code";
                    GrdSummary[0, 2] = "Part Name";
                    GrdSummary[0, 3] = "Amount";
                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;


                    double Total = 0.00;
                    int count = 1;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                        GrdSummary[i + 1, 1] = Data.Tables[1].Rows[i]["PartCode"];
                        GrdSummary[i + 1, 2] = Data.Tables[1].Rows[i]["ItemName"];
                        GrdSummary[i + 1, 3] = Data.Tables[1].Rows[i]["Amount"];
                        Total = Total + Convert.ToDouble(Data.Tables[1].Rows[i]["Amount"]);
                    }
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 2] = "TOTAL";
                    GrdSummary[GrdSummary.Rows - 1, 3] = Total.ToString();
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.Font = new System.Drawing.Font("Arial", 10, FontStyle.Bold);
                    cc1.BackColor = Color.LightGray;
                    SW.SWRowHeaderNocomp(GrdSummary);
                    //GrdSummary.Cols.Count = GrdSummary.Cols.Count + 10;
                    //GrdSummary.Rows.Count = GrdSummary.Rows.Count + 15;
                  //  GrdSummary.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void QuantityMonth()
        {
            try
            {
                string From = "", To = "";
                if (CmbFromMon.Text != "" && CmbToMon.Text != "")
                {
                    From = SW.FromToMonthProcess(CmbFromMon, CmbToMon);
                    To = "Empty";
                }

                System.Data.DataTable DtData = new System.Data.DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));
                DataSet Data = new DataSet();
                Data = BL.InvoiceItemChartReport(txtRMCode.Text, MdlAuto.StrAccYear, "InvoiceItemQtyMonth", From, To, TxtCustCode.Text);
                DataTable dt = new DataTable();
                dt = Data.Tables[1];
                if (Data.Tables[0].Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Quantity");
                    ChartArea CA = chart1.ChartAreas[0];

                    // chart1.Series.Add("CurrMonth");
                    //  this.chart1.Titles.Add("PP Price Trend(INR)"+"-" + Year + "" +CmbFromMonth.Text+""+"to"+""+CmbToMonth.Text);
                    this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Invoice Item Report" + " " + MdlAuto.StrAccYear, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
                    this.chart1.Palette = ChartColorPalette.Excel;
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                    //  chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 1;
                    chart1.Series["Quantity"].IsValueShownAsLabel = false;

                    chart1.Series["Quantity"].ChartType = SeriesChartType.Column;
                    //   chart1.Series["FinalWeightPrice"].XValueMembe
                    // chart1.Series["FinalWeightPrice"].
                    // chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Part Code";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Qty";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.Series["Quantity"].XValueMember = "MonthName";
                    chart1.Series["Quantity"].YValueMembers = "Quantity";
                    chart1.Series["Quantity"].Color = Color.SkyBlue;
                    chart1.Series["Quantity"].BorderWidth = 3;

                    chart1.DataSource = Data;
                    chart1.DataBind();
                    if (Data.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Data.Tables[0].Rows.Count; i++)
                        {
                            chart1.Series[0].Points[i]["Exploded"] = "true";
                        }
                    }
                    // FillMonthly(Data, Year);
                }
                else
                {

                    chart1.Update();
                    chart1.Series[0].Points.Clear();
                    MessageBox.Show("No Data's Found", SW.strCompanyName);
                    GrdSummary.Rows = 1;
                }
                if (Data.Tables[1].Rows.Count > 0)
                {
                    GrdSummary.Rows = 1;
                    GrdSummary[0, 0] = "S.No";
                    GrdSummary[0, 1] = "Part Code";
                    GrdSummary[0, 2] = "Part Name";
                    GrdSummary[0, 3] = "Quantity";
                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;


                    double Total = 0.00, ForeCastTotal = 0.00;
                    int count = 1;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                        GrdSummary[i + 1, 1] = Data.Tables[1].Rows[i]["PartCode"];
                        GrdSummary[i + 1, 2] = Data.Tables[1].Rows[i]["ItemName"];
                        GrdSummary[i + 1, 3] = Data.Tables[1].Rows[i]["Quantity"];
                        Total = Total + Convert.ToDouble(Data.Tables[1].Rows[i]["Quantity"]);
                    }
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 2] = "TOTAL";
                    GrdSummary[GrdSummary.Rows - 1, 3] = Total.ToString();
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.Font = new System.Drawing.Font("Arial", 10, FontStyle.Bold);
                    cc1.BackColor = Color.LightGray;

                    SW.SWRowHeaderNocomp(GrdSummary);
                    //GrdSummary.Cols.Count = GrdSummary.Cols.Count + 10;
                    //GrdSummary.Rows.Count = GrdSummary.Rows.Count + 15;
                 //   GrdSummary.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ValueMonth()
        {
            try
            {
                string From = "", To = "";
                if (CmbFromMon.Text != "" && CmbToMon.Text != "")
                {
                    From = SW.FromToMonthProcess(CmbFromMon, CmbToMon);
                    To = "Empty";
                }
                DataSet Data = new DataSet();
                Data = BL.InvoiceItemChartReport(txtRMCode.Text, MdlAuto.StrAccYear, "InvoiceItemAmountMonth", From, To, TxtCustCode.Text);
                DataTable dt = new DataTable();
                dt = Data.Tables[1];
                //  Data = BL.RMPriceChart(txtRMCode.Text, From, To, "Overall", Year);
                if (Data.Tables[0].Rows.Count > 0)
                {
                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("Amount");
                    ChartArea CA = chart1.ChartAreas[0];

                    // chart1.Series.Add("CurrMonth");
                    //  this.chart1.Titles.Add("PP Price Trend(INR)"+"-" + Year + "" +CmbFromMonth.Text+""+"to"+""+CmbToMonth.Text);
                    this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Invoice Item Report" + " " + MdlAuto.StrAccYear, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
                    this.chart1.Palette = ChartColorPalette.Excel;
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    CA.BackColor = Color.White;
                    chart1.BackColor = CA.BackColor;
                    //  chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 1;
                    chart1.Series["Amount"].IsValueShownAsLabel = false;

                    chart1.Series["Amount"].ChartType = SeriesChartType.Column;
                    //   chart1.Series["FinalWeightPrice"].XValueMembe
                    // chart1.Series["FinalWeightPrice"].
                    // chart1.ChartAreas["ChartArea1"].AxisY.Minimum = 0;
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Month Name";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "RS";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.Series["Amount"].XValueMember = "MonthName";
                    chart1.Series["Amount"].YValueMembers = "Amount";
                    chart1.Series["Amount"].Color = Color.DeepSkyBlue;
                    chart1.Series["Amount"].BorderWidth = 3;

                    chart1.DataSource = Data;
                    chart1.DataBind();
                    if (Data.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Data.Tables[0].Rows.Count; i++)
                        {
                            chart1.Series[0].Points[i]["Exploded"] = "true";
                        }
                    }
                    // FillMonthly(Data, Year);
                }
                else
                {

                    chart1.Update();
                    chart1.Series[0].Points.Clear();
                    MessageBox.Show("No Data's Found", SW.strCompanyName);
                    GrdSummary.Rows = 1;
                }
                if (Data.Tables[1].Rows.Count > 0)
                {
                    GrdSummary.Rows = 1;
                    GrdSummary[0, 0] = "S.No";
                    GrdSummary[0, 1] = "Part Code";
                    GrdSummary[0, 2] = "Part Name";
                    GrdSummary[0, 3] = "Amount";
                    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;


                    double Total = 0.00;
                    int count = 1;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows = GrdSummary.Rows + 1;
                        GrdSummary[i + 1, 1] = Data.Tables[1].Rows[i]["PartCode"];
                        GrdSummary[i + 1, 2] = Data.Tables[1].Rows[i]["ItemName"];
                        GrdSummary[i + 1, 3] = Data.Tables[1].Rows[i]["Amount"];
                        Total = Total + Convert.ToDouble(Data.Tables[1].Rows[i]["Amount"]);
                    }
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 2] = "TOTAL";
                    GrdSummary[GrdSummary.Rows - 1, 3] = Total.ToString();
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.Font = new System.Drawing.Font("Arial", 10, FontStyle.Bold);
                    cc1.BackColor = Color.LightGray;
                    SW.SWRowHeaderNocomp(GrdSummary);
                    //GrdSummary.Cols.Count = GrdSummary.Cols.Count + 10;
                    //GrdSummary.Rows.Count = GrdSummary.Rows.Count + 15;
                  //  GrdSummary.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
          
        }

        private void CmpYear_SelectedValueChanged(object sender, EventArgs e)
        {
           
        }

        private void CmpYear_SelectedIndexChanged(object sender, EventArgs e)
        {
           
               
        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void PicHelp_Click(object sender, EventArgs e)
        {
          
        }

        private void GrdSummary_Click(object sender, EventArgs e)
        {

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            ItemDetails.SendToBack();
        }

        private void BtnView_Click(object sender, EventArgs e)
        {
            ItemDetails.BringToFront();
        }

        private void chart1_MouseMove(object sender, MouseEventArgs e)
        {
            var pos = e.Location;
            if (prevPosition.HasValue && pos == prevPosition.Value)
                return;
            tooltip.RemoveAll();
            prevPosition = pos;
            var results = chart1.HitTest(pos.X, pos.Y, false, ChartElementType.PlottingArea);
            foreach (var result in results)
            {
                if (result.ChartElementType == ChartElementType.PlottingArea)
                {
                    if (CmpYear.Text == "Based on Quantity")
                    {
                        chart1.Series[0].ToolTip = "PartName = #VALX, Quantity = #VALY";
                    }
                    else if (CmpYear.Text == "Based on Value")
                    {
                        chart1.Series[0].ToolTip = "PartName = #VALX, Amount = #VALY";
                    }
                }
            } 
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {            
           try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.ShowDialog(this);
                e.Handled = true;
                //CodeGen();
            }
            else if (e.KeyChar == (int)Keys.Back)
            {
                txtRMCode.Clear();
            }
            e.Handled = true;
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceItem");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                if (e.KeyCode == Keys.Back)
                {
                    txtRMCode.Clear();
                }
            }
        }

        private void ChkMonth_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkMonth.Checked == true)
            {
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblFromDate.Visible = false;
                lbltoDate.Visible = false;
                CmbFromMon.Visible = true;
                CmbToMon.Visible = true;
                LblFromMonth.Visible = true;
                LblToMonth.Visible = true;
            }
            else if (ChkMonth.Checked == false)
            {
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                LblFromDate.Visible = true;
                lbltoDate.Visible = true;
                CmbFromMon.Visible = false;
                CmbToMon.Visible = false;
                LblFromMonth.Visible = false;
                LblToMonth.Visible = false;
            }
        }

        private void FrmInvoiceItemGraph_FormClosing(object sender, FormClosingEventArgs e)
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
