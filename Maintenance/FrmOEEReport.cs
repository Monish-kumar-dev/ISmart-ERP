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

    public partial class FrmOEEReport : Form
    {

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

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable SelectData = new DataTable();
        DataTable SelectDatanew = new DataTable();
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt2 = new DataTable();

        DataTable dtnew = new DataTable();
        DataTable dtnew1 = new DataTable();
        DataTable dtnew2 = new DataTable();
        DataTable dtnew3 = new DataTable();
        DataTable dtnew4 = new DataTable();
        DataTable dtnew5 = new DataTable();
        DataTable dtnew6 = new DataTable();
        DataTable dtnew10 = new DataTable();

        public FrmOEEReport()
        {
            InitializeComponent();
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Machine":
                    SW.SWComSearch("Select distinct a.MachineCode,c.MachineName from Tbl_PrdEntJob a, Tbl_PrdEntHd b,tbl_prdentmac c,Tbl_FlowProcessDt d where a.productionno=b.productionno and b.ProductionNo=c.ProductionNo and a.MachineCode=c.MachineCode and a.RetItemCode=d.RetItemCode and a.PartNo=d.ItemCode and accyear='" + MdlAuto.StrAccYear + "' and datepart(MONTH,b.ProductionDate) = '" + Convert.ToInt16(CmbFromMonth.SelectedIndex + 1) + "' and datepart(YEAR,b.ProductionDate) = '" + TxtFromYear.Text + "'", "Machine", "a.MachineCode", "c.MachineName", this, "Where", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
  
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Machine":
                    TxtMachineCode.Text = FrmView.listvar;
                    TxtMachineName.Text = FrmView.ListSubVar;
                    break;

            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                GrdSummary.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

                dt = BL.OEEReport("ProcessMachine",TxtMachineCode.Text, Convert.ToInt16(CmbFromMonth.SelectedIndex + 1), TxtFromYear.Text, MdlAuto.StrAccYear);
                dt1 = BL.OEEReport("ProcessTotalAcceptQty", TxtMachineCode.Text, Convert.ToInt16(CmbFromMonth.SelectedIndex + 1), TxtFromYear.Text, MdlAuto.StrAccYear);
                dt2 = BL.OEEReport("ProcessTotalProductionTime", TxtMachineCode.Text, Convert.ToInt16(CmbFromMonth.SelectedIndex + 1), TxtFromYear.Text, MdlAuto.StrAccYear);

                int rowcount = dt.Rows.Count;
                GrdSummary.Rows.Count = 1;
                GrdSummary.Cols.Count = 22;
                //GrdSummary.WordWrap = true;
                GrdSummary[0, 0] = "S.No";
                GrdSummary[0, 1] = "Day";
                GrdSummary[0, 2] = "Shift";
                GrdSummary[0, 3] = "Operator Name";
                GrdSummary[0, 4] = "Machine Code";
                GrdSummary[0, 5] = "Machine Name";
                GrdSummary[0, 6] = "Part Code";
                GrdSummary[0, 7] = "Part Name";
                GrdSummary[0, 8] = "PartNo-Op";
                GrdSummary[0, 9] = "Accepted Qty";
                GrdSummary[0, 10] = "Total Accepted Qty";
                GrdSummary[0, 11] = "CycleTime (Minutes)";
                GrdSummary[0, 12] = "Produced Time (Minutes)";
                GrdSummary[0, 13] = "Total Produced Time (Minutes)";
                GrdSummary[0, 14] = "Rejected Qty";
                GrdSummary[0, 15] = "Rejected Time (Minutes)";
                GrdSummary[0, 16] = "Total Rejected Time (Minutes)";
                GrdSummary[0, 17] = "Effective Hours (Minutes)";
                GrdSummary[0, 18] = "ROA";
                GrdSummary[0, 19] = "ROP";
                GrdSummary[0, 20] = "ROQ";
                GrdSummary[0, 21] = "OEE";
               
                double TotalQty = 0.00;
                if (dt.Rows.Count > 0)
                {

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSummary.Rows.Count = GrdSummary.Rows.Count + 1;
                        GrdSummary[GrdSummary.Rows.Count - 1, 1] = dt.Rows[i]["PDay"].ToString();
                        GrdSummary[GrdSummary.Rows.Count - 1, 2] = dt.Rows[i]["Shift"].ToString();
                        GrdSummary[GrdSummary.Rows.Count - 1, 3] = dt.Rows[i]["OperatorName"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 4] = dt.Rows[i]["MachineCode"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 5] = dt.Rows[i]["MachineName"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 6] = dt.Rows[i]["PartNo"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 7] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        GrdSummary[GrdSummary.Rows.Count - 1, 8] = dt.Rows[i]["OpPartNo"];
                        GrdSummary[GrdSummary.Rows.Count - 1, 9] = dt.Rows[i]["AcceptQty"];
                        if (dt1.Rows.Count > 0)
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 10] = dt1.Rows[0]["AcceptQty"];
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 10] = 0.00;
                        }
                        if (dt.Rows[i]["CycletimeMinutes"].ToString() != "0" && dt.Rows[i]["CycletimeMinutes"].ToString() != null)
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 11] = Convert.ToDecimal(dt.Rows[i]["CycletimeMinutes"]).ToString("#");
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 11] = 0;
                        }

                        if (dt.Rows[i]["ProducedQty"].ToString() != "0" && dt.Rows[i]["ProducedQty"].ToString() != null)
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 12] = Convert.ToDecimal(dt.Rows[i]["ProducedQty"]).ToString("#");
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 12] = 0;
                        }
                        if (dt2.Rows.Count > 0)
                        {
                            if (dt2.Rows[0]["ProducedQty"].ToString() != "0" && dt2.Rows[0]["ProducedQty"].ToString() != null)
                            {
                                GrdSummary[GrdSummary.Rows.Count - 1, 13] = Convert.ToDecimal(dt2.Rows[0]["ProducedQty"]).ToString("#");
                            }
                            else
                            {
                                GrdSummary[GrdSummary.Rows.Count - 1, 13] = 0;
                            }
                        }
                        else
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 13] = 0;
                        }
                        GrdSummary[GrdSummary.Rows.Count - 1, 14] = dt.Rows[i]["RejQty"];

                        if (GrdSummary[GrdSummary.Rows.Count - 1, 11] != null && GrdSummary[GrdSummary.Rows.Count - 1, 11] != "")
                        {
                            GrdSummary[GrdSummary.Rows.Count - 1, 15] = Convert.ToDouble(GrdSummary[GrdSummary.Rows.Count - 1, 11]) * Convert.ToDouble(GrdSummary[GrdSummary.Rows.Count - 1, 14]);
                        }

                        if (GrdSummary[GrdSummary.Rows.Count - 1, 11] != null && GrdSummary[GrdSummary.Rows.Count - 1, 11] != "")
                        {
                            TotalQty = TotalQty + Convert.ToDouble(GrdSummary[GrdSummary.Rows.Count - 1, 11]) * Convert.ToDouble(GrdSummary[GrdSummary.Rows.Count - 1, 14]);
                        }

                    }
                    for (int j = 1; j < dt.Rows.Count; j++)
                    {
                        GrdSummary[j, 16] = Convert.ToDecimal(TotalQty).ToString("#");
                    }
                    for (int i = 1; i < GrdSummary.Rows.Count; i++)
                    {
                        if (dt2.Rows[0]["ProducedQty"].ToString() != "0.0000" && dt2.Rows[0]["ProducedQty"].ToString() != null)
                        {
                            double a = Convert.ToDouble(Convert.ToDecimal(dt2.Rows[0]["ProducedQty"]));
                            double b = Convert.ToDouble(Convert.ToDecimal(TotalQty));
                            double c = (a - b);

                            GrdSummary[i, 17] = c.ToString("#");
                            if (GrdSummary[i, 17] != "" && GrdSummary[i, 17] != null)
                            {
                                GrdSummary[i, 18] = Math.Round(((Convert.ToDouble(GrdSummary[i, 17]) / Convert.ToDouble(dt2.Rows[0]["ProducedQty"])) * 100), 2);
                                GrdSummary[i, 19] = Math.Round(((Convert.ToDouble(GrdSummary[i, 17]) / Convert.ToDouble(dt2.Rows[0]["ProducedQty"])) * 100), 2);
                            }
                            GrdSummary[i, 20] = Math.Round(((Convert.ToDouble(dt2.Rows[0]["ProducedQty"]) - Convert.ToDouble(TotalQty)) / Convert.ToDouble(dt2.Rows[0]["ProducedQty"])) * 100, 2);
                            double d = Math.Round(((Convert.ToDouble(GrdSummary[i, 18]) * Convert.ToDouble(GrdSummary[i, 19]) * Convert.ToDouble(GrdSummary[i, 20])) / 10000), 2);
                            GrdSummary[i, 21] = d;
                        }
                    }
                   

                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.LightBlue;
                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor2");
                    cc2.BackColor = Color.LightSalmon;
                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor3");
                    cc3.BackColor = Color.WhiteSmoke;
                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc4.BackColor = Color.LightPink;
                    //C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor5");
                    //cc5.BackColor = Color.PaleTurquoise;
                    //C1.Win.C1FlexGrid.CellStyle cc6 = this.GrdSummary.Styles.Add("ColumnColor6");
                    //cc6.BackColor = Color.PaleGoldenrod;
                    //C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor7");
                    //cc7.BackColor = Color.LightSalmon;
                    //C1.Win.C1FlexGrid.CellStyle cc8 = this.GrdSummary.Styles.Add("ColumnColor8");
                    //cc8.BackColor = Color.LightSkyBlue;
                    //C1.Win.C1FlexGrid.CellStyle cc9 = this.GrdSummary.Styles.Add("ColumnColor9");
                    //cc9.BackColor = Color.LightSteelBlue;
                    //C1.Win.C1FlexGrid.CellStyle cc10 = this.GrdSummary.Styles.Add("ColumnColor10");
                    //cc10.BackColor = Color.LightPink;
                    //C1.Win.C1FlexGrid.CellStyle cc11 = this.GrdSummary.Styles.Add("ColumnColor11");
                    //cc11.BackColor = Color.LightSalmon;
                    //C1.Win.C1FlexGrid.CellStyle cc12 = this.GrdSummary.Styles.Add("ColumnColor12");
                    //cc12.BackColor = Color.LightSkyBlue;
                    //C1.Win.C1FlexGrid.CellStyle cc13 = this.GrdSummary.Styles.Add("ColumnColor13");
                    //cc13.BackColor = Color.LightYellow;
                    C1.Win.C1FlexGrid.CellStyle cc14 = this.GrdSummary.Styles.Add("ColumnColor14");
                    cc14.BackColor = Color.Linen;

                    this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor14"];
                    this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor14"];

                    this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor2"];

                    this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor3"];
                    this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor3"];
                    this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor3"];
                    this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor3"];
                    this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor3"];

                    this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor1"];
                    this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor1"];
                    this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor1"];
                    this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor1"];
                  
                    SW.SWRowHeaderNocomp(GrdSummary);
                }
           

            }
            GrdSummary.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            GrdSummary.AutoSizeCols();
        }

        private void FrmOEEReport_Load(object sender, EventArgs e)
        {

        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Machine");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReport");
            FrmV.ShowDialog(this);
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrdSummary.Rows.Count = 1;
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            TxtFromYear.Clear();
            CmbFromMonth.SelectedIndex = -1;
        }

        private void CmbFromMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
        }
    }
}
