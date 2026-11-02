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
    public partial class FrmProductionMachineVsSummary : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmProductionMachineVsSummary()
        {
            InitializeComponent();
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmProductionMachineVsSummary");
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
                if((int)e.KeyCode == KeyCode)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmProductionMachineVsSummary");
                    FrmV.Show(this);
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmProductionMachineVsSummary");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch(Exception ex)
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

        private void FrmProductionMachineVsSummary_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Machine Vs Summary - ESCON");
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            //Cmbmonth.Items.Clear();
            TxtAccYear.Text = MdlAuto.StrAccYear;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Machine Vs Summary - ESCON");
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            ChlIdleHours.Checked = false;
            Cmbmonth.SelectedIndex = -1;
            CmbType1.SelectedIndex = -1;
            ProdMacVsSum.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                ProdMacVsSum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (Cmbmonth.Text == "")
                {
                    MessageBox.Show("Month Should not be empty");
                    return;
                }
                if (CmbType1.Text == "")
                {
                    MessageBox.Show("Type Should not be empty");
                    return;
                }

                if (TxtMachineCode.Text == "" && CmbType1.Text == "Production Machine Vs Summary")
                {
                    LoadReport1();
                }
                else if (TxtMachineCode.Text != "" && CmbType1.Text == "Production Machine Vs Summary")
                {
                    LoadReport();
                }
                else if (TxtMachineCode.Text == "" && CmbType1.Text == "Idle Hours")
                {
                    LoadIdleReport();
                }
                else if (TxtMachineCode.Text != "" && CmbType1.Text == "Idle Hours")
                {
                    LoadIdleReport1();
                }
                else if (TxtMachineCode.Text == "" && CmbType1.Text == "Idle Hours Summary")
                {
                    LoadIdleSummaryReport();
                }
                else if (TxtMachineCode.Text != "" && CmbType1.Text == "Idle Hours Summary")
                {
                    LoadIdleSummaryReport1();
                }
                //if (TxtMachineCode.Text == "" && ChlIdleHours.Checked == false && ChkIdleSummary.Checked == false)
                //{
                //    LoadReport1();
                //}
                //else if (TxtMachineCode.Text != "" && ChlIdleHours.Checked == false && ChkIdleSummary.Checked == false)
                //{
                //    LoadReport();
                //}
                //else if (TxtMachineCode.Text == "" && ChlIdleHours.Checked == true)
                //{
                //    LoadIdleReport();
                //}
                //else if (TxtMachineCode.Text != "" && ChlIdleHours.Checked == true)
                //{
                //    LoadIdleReport1();
                //}
                //else if (TxtMachineCode.Text == "" && ChkIdleSummary.Checked == true)
                //{
                //    LoadIdleSummaryReport();
                //}
                //else if (TxtMachineCode.Text != "" && ChkIdleSummary.Checked == true)
                //{
                //   LoadIdleSummaryReport1();
                //}
                ProdMacVsSum.AllowSorting = AllowSortingEnum.None;               
            }
            catch(Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Cmbmonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbmonth.Text == "January" || Cmbmonth.Text == "February" || Cmbmonth.Text == "March")
            {
                string result1 = TxtAccYear.Text.Substring(5, 4);
                txtYr.Text = Convert.ToString(result1);
                //txtYr.Text = DateTime.Now.ToString("yyyy");
            }
            else
            {
                TxtAccYear.Text = MdlAuto.StrAccYearNew;
                string result = TxtAccYear.Text.Substring(0, 4);
                txtYr.Text = Convert.ToString(result);

            }
        }
        private void LoadReport()
        {
            DataTable dt = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();

            dt = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "ProductionHoursMachineWise",0,"");
            AllDays = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "AllDays",0,"");

            ProdMacVsSum.Rows = 2;
            ProdMacVsSum.FixedRows = 2;
            ProdMacVsSum.Cols = 3;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;


            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "DATE";
            ProdMacVsSum[0, 2] = "Work Days";
            ProdMacVsSum[1, 0] = "S.No";
            ProdMacVsSum[1, 1] = "DATE";
            ProdMacVsSum[1, 2] = "Work Days";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode", "MachineName");
            }

            if (Dataview.Rows.Count > 0)
            {

                for (int i = 0; i < Dataview.Rows.Count; i++)
                {
                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 3;
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 3] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 3] = "Worked Hours";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Total Strokes";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "UPH";
                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);
                 }

            }
            int colscount = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ProductionDate"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 2] = AllDays.Rows[i]["Dayname"].ToString();
                }

            }

            for (int n = 2; n < ProdMacVsSum.Rows; n++)
            {
                for (int j = 3; j < colscount - 1; j += 3)
                {
                    var Results1 = from row in dt.AsEnumerable()
                                   where ((row.Field<String>("ProductionDate") == Convert.ToString(ProdMacVsSum[n, 1])) && row.Field<string>("Dayname") == Convert.ToString(ProdMacVsSum[n, 2]))
                                   select row;

                    DataTable Found1 = new DataTable();
                    if (Results1.Any())
                    {
                        Found1 = Results1.CopyToDataTable();
                    }
                    if (Found1.Rows.Count > 0)
                    {
                        ProdMacVsSum[n, j] = Found1.Rows[0]["ProdHours"].ToString();
                        ProdMacVsSum[n, j + 1] = Found1.Rows[0]["PrdQty"].ToString();
                        ProdMacVsSum[n, j + 2] = Found1.Rows[0]["UPH"].ToString();

                    }
                    else
                    {
                        ProdMacVsSum[n, j] = "00:00:00";
                        ProdMacVsSum[n, j + 1] = "0.00";
                        ProdMacVsSum[n, j + 2] = "0.00";
                    }

                }

            }
            //total
            //ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
            //ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = "GRAND TOTAL";

            //for (int i = 3; i < ProdMacVsSum.Cols; i++)
            //{
            //    ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
            //}
            ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
            ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = "GRAND TOTAL";

            for (int i = 3; i < ProdMacVsSum.Cols; i++)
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
                if (Convert.ToString(ProdMacVsSum[1, i]) == "Worked Hours")
                {
                    for (int j = 2; j < ProdMacVsSum.Rows - 1; j++)
                    {
                        //res = TimeSpan.Parse(Convert.ToString(ProdMacVsSum[j, i]));
                        Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                        Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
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

                    ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
                }
                else if (Convert.ToString(ProdMacVsSum[1, i]) != "UPH")
                {
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
                }

            }

            for (int j = ProdMacVsSum.Rows - 1; j <= ProdMacVsSum.Rows - 1; j++)
            {
                String Othours = "0";
                String Othours1 = "0";
                double OT = 0.00;
                double OT1 = 0.00;
                double Min = 0.00;
                String Total = "0.00";
                String Strokes = "0";
                double Total1 = 0.00;
                double Strokes1 = 0.00;
                double UPH = 0.00;
                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Worked Hours")
                    {
                        Othours = Convert.ToString(ProdMacVsSum[j, i]);
                        string[] sps;
                        sps = Othours.Split(":".ToCharArray());
                        Othours = sps[0];
                        Othours1 = sps[1];
                        OT = int.Parse(Othours);
                        OT1 = int.Parse(Othours1);
                        Min = Math.Round((OT1 / 60) * 100);
                        Total = OT + "." + Min;

                    }
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Total Strokes")
                    {
                        Strokes = Convert.ToString(ProdMacVsSum[j, i]);
                        Strokes1 = int.Parse(Strokes);
                    }
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "UPH")
                    {
                        Total1 = double.Parse(Total);
                        if (Total1 > 0)
                        {
                            UPH = (Strokes1 / Total1);
                            ProdMacVsSum[j, i] = Math.Round(UPH, 2);
                        }
                        else
                        {
                            ProdMacVsSum[j, i] = 0.00;
                        }
                    }
                }
            }
            ProdMacVsSum.set_MergeCol(0, true);
            ProdMacVsSum.set_MergeRow(0, true);
            ProdMacVsSum.AutoSizeCols();
            ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, true);
            ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, Color.DarkGray);

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.set_MergeRow(0, true);
            ProdMacVsSum.set_MergeRow(1, true);
            ProdMacVsSum.set_MergeCol(0, true);
            ProdMacVsSum.set_MergeCol(1, true);
            ProdMacVsSum.set_MergeCol(2, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 3, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 2, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 1, true);
        }
        private void LoadReport1()
        {
            TimeSpan res=TimeSpan.Parse("00:00:00");
            DataTable dt = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();

            dt = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "ProductionHours",0,"");
            AllDays = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "AllDays",0,"");

            ProdMacVsSum.Rows = 2;
            ProdMacVsSum.FixedRows = 2;
            ProdMacVsSum.Cols = 3;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
            

            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "DATE";
            ProdMacVsSum[0, 2] = "Work Days";
            ProdMacVsSum[1, 0] = "S.No";
            ProdMacVsSum[1, 1] = "DATE";
            ProdMacVsSum[1, 2] = "Work Days";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode", "MachineName");
            }

            if (Dataview.Rows.Count > 0)
            {
               
                for (int i = 0; i < Dataview.Rows.Count; i++)
                {
                    //ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["OpCode"].ToString();
                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 3;
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 3] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 3] = "Worked Hours";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Total Strokes";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "UPH";
                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);
                    //ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;
                }

            }
            int colscount1 = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ProductionDate"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 2] = AllDays.Rows[i]["Dayname"].ToString();
                }

            }
            for (int i = 2; i < ProdMacVsSum.Rows; i ++)
            {
                for (int k = 3; k < colscount1 - 1; k += 3)
                {
                    var Results2 = from row in dt.AsEnumerable()
                                   where ((row.Field<String>("ProductionDate") == Convert.ToString(ProdMacVsSum[i, 1])) && row.Field<string>("Dayname") == Convert.ToString(ProdMacVsSum[i, 2]) &&  row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k]))  //&& row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k])
                                   select row;

                    DataTable Found2 = new DataTable();
                    if (Results2.Any())
                    {
                        Found2 = Results2.CopyToDataTable();
                    }
                    if (Found2.Rows.Count > 0)
                    {
                        ProdMacVsSum[i, k] = Found2.Rows[0]["ProdHours"].ToString();
                       
                        ProdMacVsSum[i, k + 1] = Found2.Rows[0]["PrdQty"].ToString();
                        ProdMacVsSum[i, k + 2] = Found2.Rows[0]["UPH"].ToString();

                    }
                    else
                    {
                        ProdMacVsSum[i, k] = "00:00:00";
                        ProdMacVsSum[i, k + 1] = "0.00";
                        ProdMacVsSum[i, k + 2] = "0.00";
                    }
                   

                }

            }
            //Col total
            ProdMacVsSum.Cols = ProdMacVsSum.Cols + 3;
            ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = "TOTAL";
            ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = "TOTAL";
            ProdMacVsSum[0, ProdMacVsSum.Cols - 3] = "TOTAL";
            ProdMacVsSum[1, ProdMacVsSum.Cols - 3] = "Total Worked Hours";
            ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Total Strokes";
            ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "Total UPH";

            for (int j = 2; j < ProdMacVsSum.Rows; j++)
            {
                String Othours12 = "0";
                String Othours13 = "0";
                double TmpTimeHours1 = 0.00;
                double TmpTimeMin1 = 0.00;


                double TotalTimeHours1 = 0.00;
                double TotalTimeMIN1 = 0.00;
                String Total16 = "00:00:00";
                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Worked Hours")
                    {
                        Othours12 = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                        Othours13 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
                        //TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                        TmpTimeHours1 = int.Parse(Othours12);
                        TmpTimeMin1 = int.Parse(Othours13);
                        TotalTimeHours1 += TmpTimeHours1;
                        TotalTimeMIN1 += TmpTimeMin1;
                        if (TotalTimeMIN1 > 60)
                        {
                            double n = (TotalTimeMIN1) % 60;
                            TotalTimeMIN1 = n;
                            TotalTimeHours1 = TotalTimeHours1 + 1;
                            Total16 = TotalTimeHours1 + ":" + TotalTimeMIN1 + ":" + 00;
                        }

                        else
                        {
                            Total16 = TotalTimeHours1 + ":" + TotalTimeMIN1 + ":" + 00;
                        }
                    }
                }
                ProdMacVsSum[j, ProdMacVsSum.Cols - 3] = Total16;
            }

            for (int j = 2; j < ProdMacVsSum.Rows; j++)
            {
                double Strokes = 0.00;
                double TotalStrokes = 0.00;
                double UPH = 0.00;

                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Total Strokes")
                    {
                        Strokes = Convert.ToDouble(ProdMacVsSum[j, i]);
                        TotalStrokes += Strokes;
                    }
                }
                ProdMacVsSum[j, ProdMacVsSum.Cols - 2] = TotalStrokes;
            }

            //for (int j = 2; j < ProdMacVsSum.Rows; j++)
            //{
            //    double u = 0.00;
            //    double UPH = 0.00;
            //    for (int i = 3; i < ProdMacVsSum.Cols; i++)
            //    {
            //        if (Convert.ToString(ProdMacVsSum[1, i]) == "UPH")
            //        {
            //            u = Convert.ToDouble(ProdMacVsSum[j, i]);
            //            UPH += u;
            //        }
            //    }
            //    ProdMacVsSum[j, ProdMacVsSum.Cols - 1] = Math.Round(UPH, 2);
            //}

            //Total UPH CAlculation
            for (int j = 2; j < ProdMacVsSum.Rows; j++)
            {
                String Othours = "0";
                String Othours1 = "0";
                double OT = 0.00;
                double OT1 = 0.00;
                double Min = 0.00;
                String Total = "0.00";
                String Strokes = "0.00";
                double Total1 = 0.00;
                double Strokes1 = 0.00;
                double UPH = 0.00;
                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Total Worked Hours")
                    {
                        Othours = Convert.ToString(ProdMacVsSum[j, i]);
                        string[] sps;
                        sps = Othours.Split(":".ToCharArray());
                        Othours = sps[0];
                        Othours1 = sps[1];
                        OT = int.Parse(Othours);
                        OT1 = int.Parse(Othours1);
                        Min = Math.Round((OT1 / 60) * 100);
                        Total = OT + "." + Min;

                    }
                    if (Convert.ToString(ProdMacVsSum[1, ProdMacVsSum.Cols - 2]) == "Total Strokes")
                    {
                        Strokes = Convert.ToString(ProdMacVsSum[j, ProdMacVsSum.Cols - 2]);
                        Strokes1 = int.Parse(Strokes);
                    }
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Total UPH")
                    {
                        Total1 = double.Parse(Total);
                        if (Total1 > 0)
                        {
                            UPH = (Strokes1 / Total1);
                            ProdMacVsSum[j, i] = Math.Round(UPH, 2);
                        }
                        else
                        {
                            ProdMacVsSum[j, i] = 0.00;
                        }
                        ProdMacVsSum[j, ProdMacVsSum.Cols - 1] = Math.Round(UPH, 2);
                    }

                }
                
            }

            //Total
            ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
            ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = "GRAND TOTAL";

            for (int i = 3; i < ProdMacVsSum.Cols; i++)
            {
                //res = TimeSpan.Parse("00:00:00");
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                //double TotalOT = 0.00, TotalTiffen = 0.00;
                //TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                //TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;
                if (Convert.ToString(ProdMacVsSum[1, i]) == "Worked Hours")
                {
                    for (int j = 2; j < ProdMacVsSum.Rows - 1; j++)
                    {
                        // res = TimeSpan.Parse(Convert.ToString(ProdMacVsSum[j, i]));
                        Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                        Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
                        //TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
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

                    ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
                }
              
                else if (Convert.ToString(ProdMacVsSum[1, i]) != "UPH")
                {
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
                }

            }


            //Total Worked Hours
            for (int i = ProdMacVsSum.Cols - 3; i < ProdMacVsSum.Cols  ; i++)
            {
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;

                if (Convert.ToString(ProdMacVsSum[1, i]) == "Total Worked Hours")
                {
                    for (int j = 2; j < ProdMacVsSum.Rows - 1; j++)
                    {
                        Othours = Convert.ToString(ProdMacVsSum[j, i]);
                        string[] sps;
                        sps = Othours.Split(":".ToCharArray());
                        Othours = sps[0];
                        Othours1 = sps[1];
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
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 3] = Total;

                }
            }
            //UPH Caluclation
            for (int j = ProdMacVsSum.Rows - 1; j <= ProdMacVsSum.Rows - 1;j++ )
            {
                String Othours = "0";
                String Othours1 = "0";
                double OT = 0.00;
                double OT1 = 0.00;
                double Min = 0.00;
                String Total = "0.00";
                String Strokes = "0";
                double Total1 = 0.00;
                double Strokes1 = 0.00;
                double UPH = 0.00;
                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Worked Hours")
                    {
                        Othours = Convert.ToString(ProdMacVsSum[j, i]);
                        string[] sps;
                        sps = Othours.Split(":".ToCharArray());
                        Othours = sps[0];
                        Othours1 = sps[1];
                        OT = int.Parse(Othours);
                        OT1 = int.Parse(Othours1);
                        Min = Math.Round((OT1 / 60)*100);
                        Total = OT + "." + Min;
                        
                    }
                    if(Convert.ToString(ProdMacVsSum[1, i]) == "Total Strokes")
                    {
                        Strokes = Convert.ToString(ProdMacVsSum[j, i]);
                        Strokes1 = int.Parse(Strokes);
                    }
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "UPH")
                    {
                        Total1 = double.Parse(Total);
                        if (Total1 > 0)
                        {
                            UPH = (Strokes1 / Total1);
                            ProdMacVsSum[j, i] = Math.Round(UPH,2);
                        }
                        else
                        {
                            ProdMacVsSum[j, i] = 0.00;
                        }
                    }
                }
            }
           
            //
            for (int j = ProdMacVsSum.Rows - 1; j <= ProdMacVsSum.Rows - 1; j++)
            {
                String Othours = "0";
                String Othours1 = "0";
                double OT = 0.00;
                double OT1 = 0.00;
                double Min = 0.00;
                String Total = "0.00";
                String Strokes = "0";
                double Total1 = 0.00;
                double Strokes1 = 0.00;
                double UPH = 0.00;
                for (int i = 3; i < ProdMacVsSum.Cols; i++)
                {
                    if (Convert.ToString(ProdMacVsSum[1, ProdMacVsSum.Cols - 3]) == "Total Worked Hours")
                    {
                        Othours = Convert.ToString(ProdMacVsSum[j, ProdMacVsSum.Cols - 3]);
                        string[] sps;
                        sps = Othours.Split(":".ToCharArray());
                        Othours = sps[0];
                        Othours1 = sps[1];
                        OT = int.Parse(Othours);
                        OT1 = int.Parse(Othours1);
                        Min = Math.Round((OT1 / 60) * 100);
                        Total = OT + "." + Min;

                    }
                    if (Convert.ToString(ProdMacVsSum[1, ProdMacVsSum.Cols - 2]) == "Total Strokes")
                    {
                        Strokes = Convert.ToString(ProdMacVsSum[j, ProdMacVsSum.Cols - 2]);
                        Strokes1 = int.Parse(Strokes);
                    }
                    if (Convert.ToString(ProdMacVsSum[1, ProdMacVsSum.Cols - 1]) == "Total UPH")
                    {
                        Total1 = double.Parse(Total);
                        if (Total1 > 0)
                        {
                            UPH = (Strokes1 / Total1);
                            ProdMacVsSum[j, ProdMacVsSum.Cols - 1 ] = Math.Round(UPH, 2);
                        }
                        else
                        {
                            ProdMacVsSum[j, ProdMacVsSum.Cols - 1] = 0.00;
                        }
                    }
                }
            }
            
            ProdMacVsSum.set_MergeCol(0, true);
            ProdMacVsSum.set_MergeRow(0, true);
            ProdMacVsSum.AutoSizeCols();
            ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, true);
            ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, Color.DarkGray);

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.set_MergeRow(0, true);
            ProdMacVsSum.set_MergeRow(1, true);
            ProdMacVsSum.set_MergeCol(0, true);
            ProdMacVsSum.set_MergeCol(1, true);
            ProdMacVsSum.set_MergeCol(2, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 3, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 2, true);
            ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 1, true);

        }

        private void ChlIdleHours_CheckedChanged(object sender, EventArgs e)
        {
            if (ChlIdleHours.Checked)
            {
                ChkIdleSummary.Checked = false;
            }

        }
        private void LoadIdleReport()
        {
            DataTable dt = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();

            AllDays = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleAllDays", 0, "");
            int no;

            if (ChlIdleHours.Checked == true)
            {
                no = 1;
            }
            else
            {
                no = 0;
            }
            dt = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleProductionHours1",no,"");
            

            ProdMacVsSum.Rows = 2;
            ProdMacVsSum.FixedRows = 2;
            ProdMacVsSum.Cols = 2;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;


            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "DATE";
           
            ProdMacVsSum[1, 0] = "S.No";
            ProdMacVsSum[1, 1] = "DATE";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode", "MachineName");
            }

            if (Dataview.Rows.Count > 0)
            {

                for (int i = 0; i < Dataview.Rows.Count; i++)
                {
                    //ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["OpCode"].ToString();
                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 2;
                    
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Idle Hours";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "Reason";
                   
                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);
                    //ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;
                }

            }
            int colscount1 = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ProductionDate"].ToString();
                 
                }

            }
            //for (int i = 2; i < ProdMacVsSum.Rows; i++)
            //{
            //    for (int k = 2; k < colscount1 - 1; k += 2)
            //    {
            //        var Results2 = from row in dt.AsEnumerable()
            //                       where ((row.Field<String>("ProductionDate") == Convert.ToString(ProdMacVsSum[i, 1]))  && row.Field<string>("MachineCode") + "-" + row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k]))  //&& row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k])
            //                       select row;

            //        DataTable Found2 = new DataTable();
            //        if (Results2.Any())
            //        {
            //            Found2 = Results2.CopyToDataTable();
            //        }
            //        if (Found2.Rows.Count > 0)
            //        {
            //            ProdMacVsSum[i, k] = Found2.Rows[0]["IdleHours"].ToString();
            //            ProdMacVsSum[i, k + 1] = Found2.Rows[0]["ReasonName"].ToString();
                       

            //        }
            //        else
            //        {
            //            ProdMacVsSum[i, k] = "00:00:00";
            //            ProdMacVsSum[i, k + 1] = "";
                        
            //        }


            //    }

            //}

            //Another Method
            if (dt.Rows.Count > 0)
            {
                for (int i = 2; i < ProdMacVsSum.Rows; i++)
                {
                    for (int k = 2; k < colscount1 - 1; k += 2)
                    {

                        dt2 = BL.ProductionMachineVsSummary(Convert.ToString(ProdMacVsSum[0, k]).Substring(0, 4), Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleProductionHours", no, Convert.ToString(ProdMacVsSum[i, 1]));
                        if (dt2.Rows.Count > 0)
                        {
                            for (int j = 0; j < dt2.Rows.Count; j++)
                            {
                                ProdMacVsSum[i, k] = dt2.Rows[j]["IdleHours"].ToString();
                                ProdMacVsSum[i, k + 1] = dt2.Rows[j]["ReasonName"].ToString();

                            }

                        }
                        else
                        {
                            ProdMacVsSum[i, k] = "00:00:00";
                            ProdMacVsSum[i, k + 1] = "";
                        }

                    }
                    //ProdMacVsSum.AutoSizeCols();
                }
            }
            //total
            if (dt.Rows.Count > 0)
            {
                ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = "GRAND TOTAL";

                for (int i = 2; i < ProdMacVsSum.Cols; i++)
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
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Idle Hours")
                    {
                        for (int j = 2; j < ProdMacVsSum.Rows - 1; j++)
                        {
                            //res = TimeSpan.Parse(Convert.ToString(ProdMacVsSum[j, i]));
                            Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                            Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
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

                        ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
                    }
                    else
                    {
                        ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
                    }

                }
                ProdMacVsSum.set_MergeCol(0, true);
                ProdMacVsSum.set_MergeRow(0, true);
                ProdMacVsSum.AutoSizeCols();
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, true);
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, Color.DarkGray);

                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.set_MergeRow(0, true);
                ProdMacVsSum.set_MergeRow(1, true);
                ProdMacVsSum.set_MergeCol(0, true);
                ProdMacVsSum.set_MergeCol(1, true);
                ProdMacVsSum.set_MergeCol(2, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 3, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 2, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 1, true);
            }
            
        }
        private void LoadIdleReport1()
        {
            DataTable dt = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();


            int no;

            if (ChlIdleHours.Checked == true)
            {
                no = 1;
            }
            else
            {
                no = 0;
            }
            dt = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "MachineIdleProductionHours1", no,"");
            AllDays = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleAllDays", 0,"");

            ProdMacVsSum.Rows = 2;
            ProdMacVsSum.FixedRows = 2;
            ProdMacVsSum.Cols = 2;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;


            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "DATE";

            ProdMacVsSum[1, 0] = "S.No";
            ProdMacVsSum[1, 1] = "DATE";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode", "MachineName");
            }

            if (Dataview.Rows.Count > 0)
            {

                for (int i = 0; i < Dataview.Rows.Count; i++)
                {
                    //ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["OpCode"].ToString();
                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 2;

                    ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Idle Hours";
                    ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "Reason";

                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);
                    //ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;
                }

            }
            int colscount1 = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ProductionDate"].ToString();

                }

            }
            //for (int i = 2; i < ProdMacVsSum.Rows; i++)
            //{
            //    for (int k = 2; k < colscount1 - 1; k += 2)
            //    {
            //        var Results2 = from row in dt.AsEnumerable()
            //                       where ((row.Field<String>("ProductionDate") == Convert.ToString(ProdMacVsSum[i, 1])) && row.Field<string>("MachineCode") + "-" + row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k]))  //&& row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k])
            //                       select row;

            //        DataTable Found2 = new DataTable();
            //        if (Results2.Any())
            //        {
            //            Found2 = Results2.CopyToDataTable();
            //        }
            //        if (Found2.Rows.Count > 0)
            //        {
            //            ProdMacVsSum[i, k] = Found2.Rows[0]["IdleHours"].ToString();
            //            ProdMacVsSum[i, k + 1] = Found2.Rows[0]["ReasonName"].ToString();

            //        }
            //        else
            //        {
            //            ProdMacVsSum[i, k] = "00:00:00";
            //            ProdMacVsSum[i, k + 1] = "";
            //        }
            //    }
            // }

            //ANother Method
            if (dt.Rows.Count > 0)
            {
                for (int i = 2; i < ProdMacVsSum.Rows; i++)
                {
                    for (int k = 2; k < colscount1 - 1; k += 2)
                    {

                        dt2 = BL.ProductionMachineVsSummary(Convert.ToString(ProdMacVsSum[0, k]).Substring(0, 4), Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "MachineIdleProductionHours", no, Convert.ToString(ProdMacVsSum[i, 1]));
                        if (dt2.Rows.Count > 0)
                        {
                            for (int j = 0; j < dt2.Rows.Count; j++)
                            {
                                ProdMacVsSum[i, k] = dt2.Rows[j]["IdleHours"].ToString();
                                ProdMacVsSum[i, k + 1] = dt2.Rows[j]["ReasonName"].ToString();

                            }

                        }
                        else
                        {
                            ProdMacVsSum[i, k] = "00:00:00";
                            ProdMacVsSum[i, k + 1] = "";
                        }

                    }
                    ProdMacVsSum.AutoSizeCols();
                }
            }
            //total
            if (dt.Rows.Count > 0)
            {
                ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = "GRAND TOTAL";

                for (int i = 2; i < ProdMacVsSum.Cols; i++)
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
                    if (Convert.ToString(ProdMacVsSum[1, i]) == "Idle Hours")
                    {
                        for (int j = 2; j < ProdMacVsSum.Rows - 1; j++)
                        {
                            //res = TimeSpan.Parse(Convert.ToString(ProdMacVsSum[j, i]));
                            Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                            Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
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

                        ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
                    }
                    else
                    {
                        ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = ProdMacVsSum.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 2, i, ProdMacVsSum.Rows - 1, i);
                    }

                }
                ProdMacVsSum.set_MergeCol(0, true);
                ProdMacVsSum.set_MergeRow(0, true);
                ProdMacVsSum.AutoSizeCols();
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, true);
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, ProdMacVsSum.Rows - 1, 0, ProdMacVsSum.Rows - 1, ProdMacVsSum.Cols - 1, Color.DarkGray);

                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.set_MergeRow(0, true);
                ProdMacVsSum.set_MergeRow(1, true);
                ProdMacVsSum.set_MergeCol(0, true);
                ProdMacVsSum.set_MergeCol(1, true);
                ProdMacVsSum.set_MergeCol(2, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 3, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 2, true);
                ProdMacVsSum.set_MergeCol(ProdMacVsSum.Cols - 1, true);
            }
           
        }

        private void LoadIdleSummaryReport()
        {
            DataTable dt = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();

            AllDays = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleSummaryReason", 0, "");
            int no;

            if (ChkIdleSummary.Checked == true)
            {
                no = 1;
            }
            else
            {
                no = 0;
            }
            dt = BL.ProductionMachineVsSummary("", Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleSummaryAllMachine", no, "");


            ProdMacVsSum.Rows = 1;
            ProdMacVsSum.FixedRows = 1;
            ProdMacVsSum.Cols = 2;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;


            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "Reason Name";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode");
            }

            if (Dataview.Rows.Count > 0)
            {

                for (int i = 0; i < Dataview.Rows.Count; i++)
                {
                    
                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;

                    //ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString();// +"-" + Dataview.Rows[i]["MachineName"].ToString();
                   // ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Idle Hours";
                   // ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "Reason";

                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);
                   
                }

            }
            int colscount1 = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    //ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ReasonName"].ToString();

                }
                SW.SWRowHeaderNocomp(ProdMacVsSum);

            }

            for (int i = 1; i < ProdMacVsSum.Rows; i++)
            {
                for (int k = 2; k < colscount1; k++)
                {
                    var Results2 = from row in dt.AsEnumerable()
                                   where ((row.Field<String>("ReasonName") == Convert.ToString(ProdMacVsSum[i, 1])) && row.Field<string>("MachineCode") == Convert.ToString(ProdMacVsSum[0, k]))  //&& row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k])
                                   select row;

                    DataTable Found2 = new DataTable();
                    if (Results2.Any())
                    {
                        Found2 = Results2.CopyToDataTable();
                    }
                    if (Found2.Rows.Count > 0)
                    {
                        ProdMacVsSum[i, k] = Found2.Rows[0]["IdleHours"].ToString();
                    }
                    else
                    {
                        ProdMacVsSum[i, k] = "00:00:00";

                    }
                }
            }

            //col total
            ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;
            ProdMacVsSum[0, ProdMacVsSum.Cols - 1 ] = "TOTAL";
            for (int j = 1; j < ProdMacVsSum.Rows; j++)
            {
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;
                for (int i = 2; i < ProdMacVsSum.Cols - 1; i++)
                {
                    Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                    Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
                    TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
                    TmpTimeHours = int.Parse(Othours);
                    TmpTimeMin = int.Parse(Othours1);
                    TotalTimeMIN += TmpTimeMin;
                    TotalTimeHours += TmpTimeHours;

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
                ProdMacVsSum[j, ProdMacVsSum.Cols - 1] = Total;
            }
            //total
            ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
            //ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;
            ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = "GRAND TOTAL";
            for (int i = 2; i < ProdMacVsSum.Cols ; i++)
            {
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;
                for (int j = 1; j < ProdMacVsSum.Rows - 1; j++)
                {
                    Othours = Convert.ToString(ProdMacVsSum[j, i]);
                    string[] sps;
                    sps = Othours.Split(":".ToCharArray());
                    Othours = sps[0];
                    Othours1 = sps[1];
                    //Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                    //Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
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

                ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
            }
    
        }

        private void LoadIdleSummaryReport1()
        {
            DataTable dt = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable AllDays = new DataTable();
            DataTable Dataview = new DataTable();

            AllDays = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "MachineIdleSummaryReason", 0, "");
            int no;

            if (ChkIdleSummary.Checked == true)
            {
                no = 1;
            }
            else
            {
                no = 0;
            }
            dt = BL.ProductionMachineVsSummary(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "IdleSummaryAllMachine1", no, "");


            ProdMacVsSum.Rows = 1;
            ProdMacVsSum.FixedRows = 1;
            ProdMacVsSum.Cols = 2;
            ProdMacVsSum.WordWrap = true;

            ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
            ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
            ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;


            ProdMacVsSum[0, 0] = "S.No";
            ProdMacVsSum[0, 1] = "Reason Name";

            if (dt.Rows.Count > 0)
            {
                Dataview = new DataView(dt).ToTable(true, "MachineCode");
            }

            if (Dataview.Rows.Count > 0)
            {

                for (int i = 0; i < Dataview.Rows.Count; i++)
                {

                    ProdMacVsSum.Cols = ProdMacVsSum.Cols + 1;

                    //ProdMacVsSum[0, ProdMacVsSum.Cols - 2] = Dataview.Rows[i]["MachineCode"].ToString() + "-" + Dataview.Rows[i]["MachineName"].ToString();
                    ProdMacVsSum[0, ProdMacVsSum.Cols - 1] = Dataview.Rows[i]["MachineCode"].ToString();// +"-" + Dataview.Rows[i]["MachineName"].ToString();
                    // ProdMacVsSum[1, ProdMacVsSum.Cols - 2] = "Idle Hours";
                    // ProdMacVsSum[1, ProdMacVsSum.Cols - 1] = "Reason";

                    ProdMacVsSum.set_ColWidth(ProdMacVsSum.Cols - 1, 100);

                }

            }
            int colscount1 = ProdMacVsSum.Cols;

            if (AllDays.Rows.Count > 0)
            {
                ProdMacVsSum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, ProdMacVsSum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                ProdMacVsSum.AllowMerging = AllowMergingEnum.FixedOnly;
                ProdMacVsSum.AllowDragging = AllowDraggingEnum.Both;
                ProdMacVsSum.AllowFreezing = AllowFreezingEnum.Both;
                for (int i = 0; i < AllDays.Rows.Count; i++)
                {
                    ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
                    //ProdMacVsSum[ProdMacVsSum.Rows - 1, 0] = AllDays.Rows[i]["rownumber"].ToString();
                    ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = AllDays.Rows[i]["ReasonName"].ToString();

                }
                SW.SWRowHeaderNocomp(ProdMacVsSum);

            }

            for (int i = 1; i < ProdMacVsSum.Rows; i++)
            {
                for (int k = 2; k < colscount1; k++)
                {
                    var Results2 = from row in dt.AsEnumerable()
                                   where ((row.Field<String>("ReasonName") == Convert.ToString(ProdMacVsSum[i, 1])) && row.Field<string>("MachineCode") == Convert.ToString(ProdMacVsSum[0, k]))  //&& row.Field<string>("MachineCode") + "-"+ row.Field<string>("MachineName") == Convert.ToString(ProdMacVsSum[0, k])
                                   select row;

                    DataTable Found2 = new DataTable();
                    if (Results2.Any())
                    {
                        Found2 = Results2.CopyToDataTable();
                    }
                    if (Found2.Rows.Count > 0)
                    {
                        ProdMacVsSum[i, k] = Found2.Rows[0]["IdleHours"].ToString();
                    }
                    else
                    {
                        ProdMacVsSum[i, k] = "00:00:00";

                    }
                }
            }
            //total
            ProdMacVsSum.Rows = ProdMacVsSum.Rows + 1;
            ProdMacVsSum[ProdMacVsSum.Rows - 1, 1] = "GRAND TOTAL";
            for (int i = 2; i < ProdMacVsSum.Cols; i++)
            {
                string Othours = "0";
                string Othours1 = "0";
                String Total = "00:00:00";
                TimeSpan TotalTime = new TimeSpan(0, 0, 0);
                TimeSpan TmpTime = new TimeSpan(0, 0, 0);
                double TotalTimeHours = 0.00;
                double TotalTimeMIN = 0.00;
                double TmpTimeHours = 0.00;
                double TmpTimeMin = 0.00;
                for (int j = 1; j < ProdMacVsSum.Rows - 1; j++)
                {

                    Othours = Convert.ToString(ProdMacVsSum[j, i]).Substring(0, 2);
                    Othours1 = Convert.ToString(ProdMacVsSum[j, i]).Substring(3, 2);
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

                ProdMacVsSum[ProdMacVsSum.Rows - 1, i] = Total;
            }
          
        }

        private void ChkIdleSummary_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkIdleSummary.Checked)
            {
                ChlIdleHours.Checked = false;
            }
        }

    }
}
