using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmOEEReportNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmOEEReportNew()
        {
            InitializeComponent();
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNew");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyCode = (int)Keys.F1;
                if ((int)e.KeyCode == KeyCode)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNew");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNew");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Machine":
                    SW.SWComSearch("select distinct a.MachineCode,b.MachineName from Tbl_PrdEntJob a,Tbl_MachineHd b,Tbl_PrdEntHd c where a.MachineCode=b.MachineCode and a.ProductionNo=c.ProductionNo and c.AccYear='" + TxtAccYear.Text + "' ", "Machine", "a.MachineCode", "b.MachineName", this, "where", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Machine":
                        TxtMachineCode.Text = FrmView.listvar;
                        TxtMachineName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOEEReport_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "OEE ReportNew");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            //Cmbmonth.Items.Clear();
            TxtAccYear.Text = MdlAuto.StrAccYear;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "OEE ReportNew");
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            Cmbmonth.SelectedIndex = -1;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            ProdOEE.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                ProdOEE.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbmonth.Text == "January" || Cmbmonth.Text == "February" || Cmbmonth.Text == "March")
            {
                string result1 = TxtAccYear.Text.Substring(5, 4);
                txtYr.Text = Convert.ToString(result1);
            }
            else
            {
                TxtAccYear.Text = MdlAuto.StrAccYearNew;
                string result = TxtAccYear.Text.Substring(0, 4);
                txtYr.Text = Convert.ToString(result);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "")
                {
                    MessageBox.Show("Type Should not be empty");
                    return;
                }
                if(TxtMachineCode.Text == "")
                {
                    MessageBox.Show("Machine Code Should not be empty");
                    return;
                }
                LoadReport();
                ProdOEE.AllowSorting = AllowSortingEnum.None;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void LoadReport()
        {
            ProdOEE.Clear();
            ProdOEE.AllowMerging = AllowMergingEnum.Free;
            ProdOEE.Rows = 0;
            ProdOEE.Rows = 1;
            ProdOEE.Rows = 2;
            ProdOEE.FixedRows = 2;
            int ColsCount = 13;
            ProdOEE.Cols = ColsCount;
            ProdOEE.WordWrap = true;

            DataTable dt = new DataTable();
            if (CmbType.Text == "Month Wise")
            {
                if(Cmbmonth.Text == "" && txtYr.Text == "")
                {
                    MessageBox.Show("Month & Year Should not be empty");
                    return;
                }
                dt = BL.OEEReportNew(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "OEEReport","","");
            }
            else
            {
                //dt = BL.OEEReportNew(TxtMachineCode.Text, DTP1.Text, TxtAccYear.Text, DTP2.Text, "DAyOEEReport");
                dt = BL.OEEReportNew(TxtMachineCode.Text, "", TxtAccYear.Text, "", "DAyOEEReport", DTP1.Text, DTP2.Text);
            }

            //ProdOEE.AllowMerging = AllowMergingEnum.res;
            //ProdOEE.AllowDragging = AllowDraggingEnum.Both;
            //ProdOEE.AllowFreezing = AllowFreezingEnum.Both;

            ProdOEE[0, 0] = "S.No";
            ProdOEE[0, 1] = "DATE";
            ProdOEE[0, 2] = "Machine Code";
            ProdOEE[0, 3] = "Machine Name";
            ProdOEE[0, 4] = "Part Code";
            ProdOEE[0, 5] = "Part Name";
            ProdOEE[0, 6] = "PartNo-OPNo";
            ProdOEE[0, 7] = "Shift";
            ProdOEE[0, 8] = "Time In HRS";
            ProdOEE[0, 9] = "Time In MIN";
            ProdOEE[0, 10] = "Shift Time In Sec";
            ProdOEE[0, 11] = "Break Time In Sec";
            ProdOEE[0, 12] = "Setting Time";
          


            ProdOEE[1, 0] = "S.No";
            ProdOEE[1, 1] = "DATE";
            ProdOEE[1, 2] = "Machine Code";
            ProdOEE[1, 3] = "Machine Name";
            ProdOEE[1, 4] = "Part Code";
            ProdOEE[1, 5] = "Part Name";
            ProdOEE[1, 6] = "PartNo-OPNo";
            ProdOEE[1, 7] = "Shift";
            ProdOEE[1, 8] = "Time In HRS";
            ProdOEE[1, 9] = "Time In MIN";
            ProdOEE[1, 10] = "Shift Time In Sec";
            ProdOEE[1, 11] = "Break Time In Sec";
            ProdOEE[1, 12] = "Setting Time";
            
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ProdOEE.Rows = ProdOEE.Rows + 1;
                    ProdOEE[ProdOEE.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 1] = Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                    ProdOEE[ProdOEE.Rows - 1, 2] = dt.Rows[i]["MachineCode"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 3] = dt.Rows[i]["MachineName"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 4] = dt.Rows[i]["PartNo"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 5] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                    ProdOEE[ProdOEE.Rows - 1, 6] = dt.Rows[i]["OpPartNo"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 7] = dt.Rows[i]["Shift"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 8] = dt.Rows[i]["PHours"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 9] = dt.Rows[i]["PMinutes"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 10] = dt.Rows[i]["PSectonds"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 11] = dt.Rows[i]["ISeconds"].ToString();
                    ProdOEE[ProdOEE.Rows - 1, 12] = dt.Rows[i]["SettingTime"].ToString();
                    
                }
            }

           
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            if (CmbType.Text == "Month Wise")
            {
                dt1 = BL.OEEReportNew(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "DownTime","","");
                dt2 = BL.OEEReportNew(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "ReasonNAme","","");
            }
            else
            {
                dt1 = BL.OEEReportNew(TxtMachineCode.Text, "", TxtAccYear.Text,"", "DayDownTime", DTP1.Text, DTP2.Text);
                dt2 = BL.OEEReportNew(TxtMachineCode.Text, "", TxtAccYear.Text,"", "DayReasonNAme", DTP1.Text, DTP2.Text);
            }
            if (dt2.Rows.Count > 0)
            {
                for (int l = 0; l < dt2.Rows.Count; l++)
                {
                    ProdOEE.Cols = ProdOEE.Cols + 1;
                    ProdOEE[0, ProdOEE.Cols - 1] = "Down Time";
                    ProdOEE[1, ProdOEE.Cols - 1] = dt2.Rows[l]["ReasonName"].ToString();
                }

            }
            else
            {
                ProdOEE.Cols = ProdOEE.Cols + 1;
                ProdOEE[0, ProdOEE.Cols - 1] = "Others";
                ProdOEE[1, ProdOEE.Cols - 1] = "00:00:00";
            }
            ColsCount = ProdOEE.Cols;
            if (dt1.Rows.Count > 0)
            {

                for (int j = 2; j < dt.Rows.Count + 2; j++)
                {
                    for (int count1 = 0; count1 < dt2.Rows.Count; count1++)
                    {
                        var Results2 = from row in dt1.AsEnumerable()
                                       where ((row.Field<String>("ProductionDate") == Convert.ToString(ProdOEE[j, 1]))
                                       && (row.Field<string>("ReasonName") == Convert.ToString(ProdOEE[1, count1 + 13]))
                                       && (row.Field<String>("PartNo") == Convert.ToString(ProdOEE[j, 4]))
                                       && (row.Field<String>("Shift") == Convert.ToString(ProdOEE[j, 7])))
                                       select row;
                        DataTable Found2 = new DataTable();
                        if (Results2.Any())
                        {
                            Found2 = Results2.CopyToDataTable();
                        }
                        if (Found2.Rows.Count > 0)
                        {
                            for (int i = 0; i < Found2.Rows.Count; i++)
                            {
                                ProdOEE[j, count1 + 13] = Found2.Rows[i]["IdleHours"].ToString();
                            }
                        }
                        else
                        {
                            ProdOEE[j, count1 + 13] = "00:00:00";
                        }
                    }
                }
            }
            ProdOEE.Cols = ProdOEE.Cols + 11;
            ProdOEE[0, ProdOEE.Cols - 11] = "Ideal RunRate(No Of Pieces Per Sec) (EX : 1/CT(30Sec))";
            ProdOEE[0, ProdOEE.Cols - 10] = "Total Pieces Produced in No's";
            ProdOEE[0, ProdOEE.Cols - 9] = "Reject Pieces";
            ProdOEE[0, ProdOEE.Cols - 8] = "Planned Production Time In Sec";
            ProdOEE[0, ProdOEE.Cols - 7] = "Operating Time In Sec";
            ProdOEE[0, ProdOEE.Cols - 6] = "OK Pieces";
            ProdOEE[0, ProdOEE.Cols - 5] = "Avalability";
            ProdOEE[0, ProdOEE.Cols - 4] = "Performance";
            ProdOEE[0, ProdOEE.Cols - 3] = "Quality Rate";
            ProdOEE[0, ProdOEE.Cols - 2] = "OEE";
            ProdOEE[0, ProdOEE.Cols - 1] = "Average OEE";

            ProdOEE[1, ProdOEE.Cols - 11] = "Ideal RunRate(No Of Pieces Per Sec) (EX : 1/CT(30Sec))";
            ProdOEE[1, ProdOEE.Cols - 10] = "Total Pieces Produced in No's";
            ProdOEE[1, ProdOEE.Cols - 9] = "Reject Pieces";
            ProdOEE[1, ProdOEE.Cols - 8] = "Planned Production Time In Sec";
            ProdOEE[1, ProdOEE.Cols - 7] = "Operating Time In Sec";
            ProdOEE[1, ProdOEE.Cols - 6] = "OK Pieces";
            ProdOEE[1, ProdOEE.Cols - 5] = "Avalability";
            ProdOEE[1, ProdOEE.Cols - 4] = "Performance";
            ProdOEE[1, ProdOEE.Cols - 3] = "Quality Rate";
            ProdOEE[1, ProdOEE.Cols - 2] = "OEE";
            ProdOEE[1, ProdOEE.Cols - 1] = "Average OEE";

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    //ProdOEE.Rows = ProdOEE.Rows + 1;
                    ProdOEE[i + 2, ProdOEE.Cols - 5] = dt.Rows[i]["Avaliable"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 4] = dt.Rows[i]["MachineEfficiency"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 3] = dt.Rows[i]["Quality"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 2] = dt.Rows[i]["OEE"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 1] = dt.Rows[i]["AverageOEE"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 11] = dt.Rows[i]["IdealRunrate"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 10] = dt.Rows[i]["PrdQty"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 9] = dt.Rows[i]["RejectQty"].ToString();
                    ProdOEE[i + 2, ProdOEE.Cols - 6] = dt.Rows[i]["AcceptQty"].ToString();
                }
            }

            ProdOEE.Rows = ProdOEE.Rows + 1;
            ProdOEE[ProdOEE.Rows - 1, 0] = "GRAND TOTAL";
            //for (int c = 6; c < ProdOEE.Cols; c++)
            //{
            //    //ProdOEE.Subtotal(AggregateEnum.Sum, 0, -1, c, "Total");
            //    //ProdOEE.SubtotalPosition = SubtotalPositionEnum.BelowData;
            //}
            for (int i = 8; i < ProdOEE.Cols; i++)
            {
                //res = TimeSpan.Parse("00:00:00");
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                //double TotalOT = 0.00, TotalTiffen = 0.00;
                TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;
                if (Convert.ToString(ProdOEE[1, i]) == "Setting Time" || Convert.ToString(ProdOEE[0, i]) == "Down Time")
                {
                    for (int j = 2; j < ProdOEE.Rows - 1; j++)
                    {
                        //res = TimeSpan.Parse(Convert.ToString(ProdMacVsSum[j, i]));
                        Othours = Convert.ToString(ProdOEE[j, i]).Substring(0, 2);
                        Othours1 = Convert.ToString(ProdOEE[j, i]).Substring(3, 2);
                        TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                        TmpTimeHours = int.Parse(Othours);
                        TmpTimeMin = int.Parse(Othours1);
                        TotalTimeHours += TmpTimeHours;
                        TotalTimeMIN += TmpTimeMin;
                        if (TotalTimeMIN > 60)
                        {
                            double n = (TotalTimeMIN) % 60;
                            TotalTimeMIN = n;
                            TotalTimeHours = TotalTimeHours + 1;
                            Total = TotalTimeHours + ":" + TotalTimeMIN + ":" + 00;
                        }

                        else
                        {
                            Total = TotalTimeHours + ":" + TotalTimeMIN + ":" + 00;
                        }

                    }

                    ProdOEE[ProdOEE.Rows - 1, i] = Total;
                }
                else if (Convert.ToString(ProdOEE[1, i]) != "Setting Time" || Convert.ToString(ProdOEE[0, i]) != "Down Time")
                {
                    ProdOEE[ProdOEE.Rows - 1, i] = ProdOEE.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdOEE.Rows - 1, i);
                }
            }

            ProdOEE.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdOEE.Rows - 1, 0, ProdOEE.Rows - 1, ProdOEE.Cols - 1, Color.DarkGray);
            ProdOEE.AllowMerging = AllowMergingEnum.Free;
            ProdOEE.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdOEE.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            ProdOEE.set_MergeRow(0 , true);
            ProdOEE.set_MergeCol(0, true);
            ProdOEE.set_MergeCol(1, true);
            ProdOEE.set_MergeCol(2, true);
            ProdOEE.set_MergeCol(3, true);
            ProdOEE.set_MergeCol(4, true);
            ProdOEE.set_MergeCol(5, true);
            ProdOEE.set_MergeCol(6, true);
            ProdOEE.set_MergeCol(7, true);
            ProdOEE.set_MergeCol(8, true);
            ProdOEE.set_MergeCol(9, true);
            ProdOEE.set_MergeCol(10, true);
            ProdOEE.set_MergeCol(11, true);
            ProdOEE.set_MergeCol(12, true);
            ProdOEE.set_MergeCol(13, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 1, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 2, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 3, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 4, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 5, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 6, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 7, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 8, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 9, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 10, true);
            ProdOEE.set_MergeCol(ProdOEE.Cols - 11, true);
            ProdOEE.set_ColHidden(ProdOEE.Cols - 8, false);
            ProdOEE.set_ColHidden(ProdOEE.Cols - 7, false);
            ProdOEE.AutoSizeCols();
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(CmbType.Text == "Month Wise")
            {
                Cmbmonth.SelectedIndex = -1;
                LblMonth.Visible = true;
                Cmbmonth.Visible = true;
                LblYear.Visible = true;
                TxtAccYear.Visible = true;
                LblFromDt.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                LblToDt.Visible = false;
                TxtMachineCode.Clear();
                TxtMachineName.Clear();
            }
            else
            {
                DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                LblMonth.Visible = false;
                Cmbmonth.Visible = false;
                LblYear.Visible = false;
                TxtAccYear.Visible = false;
                LblFromDt.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                LblToDt.Visible = true;
                TxtMachineCode.Clear();
                TxtMachineName.Clear();
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(DTP1.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(DTP1.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                DTP1.Text = "";
                //MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(DTP2.Text) > SW.SWDateNow())
            {
                DTP2.Text = "";
            }
        }
    }
}
