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
    public partial class FrmGraphicalRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();   
        public FrmGraphicalRpt()
        {
            InitializeComponent();
        }


    

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {


                DataSet Data1 = new DataSet();
                Data1 = BL.SelectGraphicalMachineRpt(MdlAuto.StrAccYear, "Process", txtRMCode.Text);
               // Data1 = BL.SelectGraphicalReport(MdlAuto.StrAccYear, "ScheduleSummary");
                if (Data1.Tables[0].Rows.Count > 0)
                {

                    this.chart1.Series.Clear();
                    chart1.ChartAreas.Clear();
                    this.chart1.Titles.Clear();
                    chart1.ChartAreas.Add("ChartArea1");
                    chart1.Series.Add("IdealHours");
                    ChartArea CA = chart1.ChartAreas[0];


                    this.chart1.Titles.Add(new System.Windows.Forms.DataVisualization.Charting.Title("Machine History Card" + " " + MdlAuto.StrAccYear, Docking.Top, new System.Drawing.Font("Verdana", 10, FontStyle.Bold), Color.Purple));
                    this.chart1.Palette = ChartColorPalette.Excel;
                    CA.AxisX.MajorGrid.Enabled = false;
                    CA.AxisX.MajorTickMark.Enabled = false;
                    CA.AxisY.MajorGrid.Enabled = false;
                    CA.AxisY.MajorTickMark.Enabled = false;
                    //   CA.BackColor = Color.White;
                    //   chart1.BackColor = CA.BackColor;

                    chart1.Series["IdealHours"].IsValueShownAsLabel = true;

                    if (CmbChartType.Text == "Bar")
                    {
                        chart1.Series["IdealHours"].ChartType = SeriesChartType.Bar;
                    }
                    else if (CmbChartType.Text == "Column")
                    {
                        chart1.Series["IdealHours"].ChartType = SeriesChartType.Column;
                    }
                    else if (CmbChartType.Text == "Line")
                    {
                        chart1.Series["IdealHours"].ChartType = SeriesChartType.Line;
                    }
                    else if (CmbChartType.Text == "Pie")
                    {
                        chart1.Series["IdealHours"].ChartType = SeriesChartType.Pie;
                    }
                    chart1.ChartAreas["ChartArea1"].AxisX.Interval = 1;
                    chart1.ChartAreas["ChartArea1"].AxisX.Title = "Machine Name";
                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Ideal Hours(Mins)";
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleForeColor = Color.Purple;
                    chart1.ChartAreas["ChartArea1"].AxisX.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    chart1.ChartAreas["ChartArea1"].AxisY.TitleFont = new System.Drawing.Font("Trebuchet MS", 12, System.Drawing.FontStyle.Bold);
                    //chart1.Series["IdealHours"].YValueType = ChartValueType.Double;
                    chart1.Series["IdealHours"].XValueMember = "MachineName";
                    chart1.Series["IdealHours"].YValueMembers = "IdealHours";
                    //chart1.Series["IdealHours"].YValueMembers = "Month";

                    chart1.Series["IdealHours"].Color = Color.DeepSkyBlue;
                    chart1.Series["IdealHours"].BorderWidth = 3;
                    chart1.DataSource = Data1;
                    chart1.DataBind();

                    if (Chk3D.Checked == true)
                    {
                        chart1.ChartAreas["ChartArea1"].Area3DStyle.Enable3D = true;
                        chart1.ChartAreas["ChartArea1"].AxisY.IsMarginVisible = true;
                    }

                }
                else
                {
                    chart1.Update();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void txtRMCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Graph");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRMCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void txtRMCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Graph");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRMCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Graph");
                    FrmV.Show(this);

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRMCode_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Item":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName from Tbl_ItemHd a,Tbl_MBDMaintainanceHD b where a.ItemCode=b.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "'","Item", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Item":
                        txtRMCode.Text = FrmView.listvar;
                        txtRMName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            txtRMCode.Clear();
            txtRMName.Clear();
            chart1.Update();
        }

        private void FrmGraphicalRpt_Load(object sender, EventArgs e)
        {

        }

        
    }
}
