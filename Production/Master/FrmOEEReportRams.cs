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
    public partial class FrmOEEReportRams : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        public FrmOEEReportRams()
        {
            InitializeComponent();
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Machine");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNewRam");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNewRam");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOEEReportNewRam");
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
            SW.SetFunctionalrights("Production", "OEEReportRam");
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            //Cmbmonth.Items.Clear();
            TxtAccYear.Text = MdlAuto.StrAccYear;
            CategoryShift();
            //ChkCategoryAll.Checked = true;
            ChktypeAll.Checked = true;
        }
        private void CategoryShift()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            DataTable DtData = new DataTable();
           // dt45 = BL.OEEReportNewram(Cmbmonth.Text, TxtYear.Text, "SHIFT", DtTmp, dt, dt);
            dt45 = BL.OEEReportNewram(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "SelectMachine", "", "", DtData);

            if (dt45.Rows.Count > 0)
            {
                ChkProductList.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkProductList.Items.Add(dt45.Rows[i]["MachineCode"].ToString());
                }
            }
        }
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "OEEReportRam");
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

            DataTable dt = new DataTable();
            DataRow DRows1 = null;
            DataTable DtDataAcc1 = new DataTable();
            DataTable DtAllocateAcc1 = new DataTable();
            DtDataAcc1.Columns.Add(new DataColumn("MachineCode", typeof(String)));

            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    string sp = str;
                    string[] sps;
                    sps = sp.Split("|".ToCharArray());
                    string Locationcode = sps[0];
                    DRows1 = DtDataAcc1.NewRow();
                    DRows1["MachineCode"] = Locationcode;
                    DtDataAcc1.Rows.Add(DRows1);
                    DtAllocateAcc1 = DtDataAcc1;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }
            if (CmbType.Text == "Month Wise")
            {
                ProdOEE.Clear();
                ProdOEE.AllowMerging = AllowMergingEnum.Free;
                ProdOEE.Rows = 0;
                ProdOEE.Rows = 1;
                //ProdOEE.Rows = 2;
                //ProdOEE.FixedRows = 2;
                int ColsCount = 21;
                ProdOEE.Cols = ColsCount;
                ProdOEE.WordWrap = true;

                Double PlannedQty = 0.00, InspectionRejection = 0.00, ProcessRejection1 = 0.00, GoodPartsProduced = 0.00,
                    TotalProduction = 0.00, ToTalAvailable = 0.00, ScheduledDownTime = 0.00, UnScheduledDownTime = 0.00,
                    OperatingTime1 = 0.00, CycleTime1 = 0.00, AvailabilityRate = 0.00, PerformanceRate = 0.00, QualityRate = 0.00, OEE1 = 0.00;

                if (Cmbmonth.Text == "" && txtYr.Text == "")
                {
                    MessageBox.Show("Month & Year Should not be empty");
                    return;
                }
                dt = BL.OEEReportNewram(TxtMachineCode.Text, Cmbmonth.Text, TxtAccYear.Text, txtYr.Text, "OEEReport", "", "", DtAllocateAcc1);

                ProdOEE[0, 0] = "S.No";
                ProdOEE[0, 1] = "Machine";
                ProdOEE[0, 2] = "Shift";
                ProdOEE[0, 3] = "Operation";
                ProdOEE[0, 4] = "Part Name";
                ProdOEE[0, 5] = "Part Number";
                ProdOEE[0, 6] = "Planned Qty";
                ProdOEE[0, 7] = "Setting & Inspection Rejection";
                ProdOEE[0, 8] = "Process Rejection";
                ProdOEE[0, 9] = "Good Parts Produced";
                ProdOEE[0, 10] = "Total Production";
                ProdOEE[0, 11] = "ToTal Available";
                ProdOEE[0, 12] = "Scheduled DownTime";
                ProdOEE[0, 13] = "UnScheduled DownTime";
                ProdOEE[0, 14] = "Operating Time";
                ProdOEE[0, 15] = "CycleTime";
                ProdOEE[0, 16] = "Availability Rate";
                ProdOEE[0, 17] = "Performance Rate";
                ProdOEE[0, 18] = "Quality Rate";
                ProdOEE[0, 19] = "OEE";
                ProdOEE[0, 20] = "Remarks";
                //ProdOEE[0, 20] = "CycleTime";
                //ProdOEE[0, 21] = "OperatorName";


                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        ProdOEE.Rows = ProdOEE.Rows + 1;
                        ProdOEE[ProdOEE.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        // ProdOEE[ProdOEE.Rows - 1, 1] = dt.Rows[i]["MachineName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 1] = dt.Rows[i]["MachineCode"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 2] = dt.Rows[i]["Shift"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 3] = dt.Rows[i]["OperationName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 4] = dt.Rows[i]["PartName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 5] = dt.Rows[i]["CustomerPartNo"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 6] = dt.Rows[i]["PlaningQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 7] = dt.Rows[i]["SettingRejection"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 8] = dt.Rows[i]["ProcessRejection"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 9] = dt.Rows[i]["AcceptQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 10] = dt.Rows[i]["PrdQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 11] = dt.Rows[i]["TotalAvalabilityHours"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 12] = dt.Rows[i]["SheduleDowntime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 13] = dt.Rows[i]["UnSheduleDowntime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 14] = dt.Rows[i]["ProdHours"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 15] = dt.Rows[i]["CycleTime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 16] = dt.Rows[i]["Avaliable"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 17] = dt.Rows[i]["MachineEfficiency"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 18] = dt.Rows[i]["Quality"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 19] = dt.Rows[i]["OEE"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 20] = dt.Rows[i]["Remarks"].ToString();

                        if (Convert.ToString(dt.Rows[i]["PlaningQty"]) != "")
                        {
                            PlannedQty = PlannedQty + Convert.ToDouble(dt.Rows[i]["PlaningQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["SettingRejection"]) != "")
                        {
                            InspectionRejection = InspectionRejection + Convert.ToDouble(dt.Rows[i]["SettingRejection"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["ProcessRejection"]) != "")
                        {
                            ProcessRejection1 = ProcessRejection1 + Convert.ToDouble(dt.Rows[i]["ProcessRejection"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["AcceptQty"]) != "")
                        {
                            GoodPartsProduced = GoodPartsProduced + Convert.ToDouble(dt.Rows[i]["AcceptQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["PrdQty"]) != "")
                        {
                            TotalProduction = TotalProduction + Convert.ToDouble(dt.Rows[i]["PrdQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["TotalAvalabilityHours"]) != "")
                        {
                            ToTalAvailable = ToTalAvailable + Convert.ToDouble(dt.Rows[i]["TotalAvalabilityHours"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["SheduleDowntime"]) != "")
                        {
                            ScheduledDownTime = ScheduledDownTime + Convert.ToDouble(dt.Rows[i]["SheduleDowntime"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["UnSheduleDowntime"]) != "")
                        {
                            UnScheduledDownTime = UnScheduledDownTime + Convert.ToDouble(dt.Rows[i]["UnSheduleDowntime"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["ProdHours"]) != "")
                        {
                            OperatingTime1 = OperatingTime1 + Convert.ToDouble(dt.Rows[i]["ProdHours"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["CycleTime"]) != "")
                        {
                            CycleTime1 = CycleTime1 + Convert.ToDouble(dt.Rows[i]["CycleTime"].ToString());
                        }
                        //if (Convert.ToString(dt.Rows[i]["Avaliable"]) != "")
                        //{
                        //    AvailabilityRate = AvailabilityRate + Convert.ToDouble(dt.Rows[i]["Avaliable"].ToString());
                        //}
                        //if (Convert.ToString(dt.Rows[i]["MachineEfficiency"]) != "")
                        //{
                        //    PerformanceRate = PerformanceRate + Convert.ToDouble(dt.Rows[i]["MachineEfficiency"].ToString());
                        //}
                        //if (Convert.ToString(dt.Rows[i]["Quality"]) != "")
                        //{
                        //    QualityRate = QualityRate + Convert.ToDouble(dt.Rows[i]["Quality"].ToString());
                        //}
                        //if (Convert.ToString(dt.Rows[i]["OEE"]) != "")
                        //{
                        //    OEE1 = OEE1 + Convert.ToDouble(dt.Rows[i]["OEE"].ToString());
                        //}

                        //ProdOEE[ProdOEE.Rows - 1, 20] = dt.Rows[i]["CycleTime"].ToString();
                        //ProdOEE[ProdOEE.Rows - 1, 21] = dt.Rows[i]["OperatorName"].ToString();

                    }

                    ProdOEE.Rows = ProdOEE.Rows + 1;
                    ProdOEE.set_IsSubtotal(ProdOEE.Rows - 1, true);
                    ProdOEE.set_RowOutlineLevel(ProdOEE.Rows - 1, 0);
                    ProdOEE[ProdOEE.Rows - 1, 0] = "Total:";
                    ProdOEE[ProdOEE.Rows - 1, 6] = PlannedQty.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 7] = InspectionRejection.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 8] = ProcessRejection1.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 9] = GoodPartsProduced.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 10] = TotalProduction.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 11] = ToTalAvailable.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 12] = ScheduledDownTime.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 13] = UnScheduledDownTime.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 14] = OperatingTime1.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 15] = CycleTime1.ToString();
                    //ProdOEE[ProdOEE.Rows - 1, 16] = AvailabilityRate.ToString();
                    //ProdOEE[ProdOEE.Rows - 1, 17] = PerformanceRate.ToString();
                    //ProdOEE[ProdOEE.Rows - 1, 18] = QualityRate.ToString();
                    //ProdOEE[ProdOEE.Rows - 1, 19] = OEE1.ToString();

                }

                //for (int c = 5; c < ProdOEE.Cols; c++)
                //{

                //    ProdOEE.Subtotal(AggregateEnum.Sum, 1, -1, c, "Total");
                //    ProdOEE.SubtotalPosition = SubtotalPositionEnum.BelowData;

                //}

                //for (int i = 6; i < ProdOEE.Cols; i++)
                //{
                //    ProdOEE[ProdOEE.Rows - 1, i] = ProdOEE.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, ProdOEE.Rows - 1, i);
                //}

                Double AvalabilityHours = 0, TotalAvalabilityHours = 0, SheduleDowntime = 0, TotalSheduleDowntime = 0, SettingREjection = 0, OperatingTime = 0;
                Double UnSheduleDowntime = 0, TotalUnSheduleDowntime = 0, Available = 0, CycleTime = 0, Performance = 0, PrdQty = 0, ProcessRejection = 0, Quality = 0, OEE = 0;
                String TotalAvailable = "";
                String TotalPerformance = "", TotalQuality = "", TotalOEE = "";
                if (dt.Rows.Count > 0)
                {
                    for (int d = 9; d < ProdOEE.Cols; d++)
                    {
                        if (Convert.ToString(ProdOEE[0, d]) == "Operating Time")
                        {
                            OperatingTime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Setting & Inspection Rejection")
                        {
                            SettingREjection = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Process Rejection")
                        {
                            ProcessRejection = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Total Production")
                        {
                            //if (ProdOEE[ProdOEE.Rows - 1, d] == "Total Production")
                            //{
                            //    PrdQty = 0.0;
                            //}
                            //else
                            //{
                            PrdQty = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            //}
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "CycleTime")
                        {
                            Double DTRows = dt.Rows.Count;
                            CycleTime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            CycleTime = Math.Round((CycleTime / DTRows), 0);
                            (ProdOEE[ProdOEE.Rows - 1, d]) = CycleTime;
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "ToTal Available")
                        {
                            AvalabilityHours = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalAvalabilityHours += AvalabilityHours;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Scheduled DownTime")
                        {
                            SheduleDowntime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalSheduleDowntime += SheduleDowntime;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "UnScheduled DownTime")
                        {
                            UnSheduleDowntime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalUnSheduleDowntime += UnSheduleDowntime;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Availability Rate")
                        {
                            if (TotalAvalabilityHours + TotalUnSheduleDowntime > 0)
                            {
                                if (((TotalAvalabilityHours + TotalUnSheduleDowntime) - (TotalSheduleDowntime + TotalUnSheduleDowntime)) > 0)
                                {
                                    Available = ((OperatingTime) / (TotalAvalabilityHours - TotalSheduleDowntime)) * 100;
                                    TotalAvailable = Convert.ToString(Math.Round(Available, 0));
                                    TotalAvailable = TotalAvailable + "%";
                                }
                                else
                                {
                                    TotalAvailable = "0%";
                                }
                            }
                            else
                            {
                                TotalAvailable = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalAvailable;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Performance Rate")
                        {
                            if (TotalAvalabilityHours + TotalUnSheduleDowntime > 0)
                            {
                                if (CycleTime > 0)
                                {
                                    if (((TotalAvalabilityHours + TotalUnSheduleDowntime) - (TotalSheduleDowntime + TotalUnSheduleDowntime)) > 0)
                                    {
                                        Performance = ((PrdQty) / ((OperatingTime * 60) / CycleTime)) * 100;
                                        TotalPerformance = Convert.ToString(Math.Round(Performance, 0));
                                        TotalPerformance = TotalPerformance + "%";
                                    }
                                    else
                                    {
                                        TotalPerformance = "0%";
                                    }
                                }
                                else
                                {
                                    TotalPerformance = "0%";
                                }
                            }
                            else
                            {
                                TotalPerformance = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalPerformance;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Quality Rate")
                        {
                            if (PrdQty > 0)
                            {
                                Quality = ((PrdQty - (ProcessRejection + SettingREjection)) / PrdQty) * 100;
                                TotalQuality = Convert.ToString(Math.Round(Quality, 0));
                                TotalQuality = TotalQuality + "%";
                            }
                            else
                            {
                                TotalQuality = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalQuality;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "OEE")
                        {
                            OEE = ((Available / 100) * (Performance / 100) * (Quality / 100)) * 100;
                            TotalOEE = Convert.ToString(Math.Round(OEE, 0));
                            TotalOEE = TotalOEE + "%";
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalOEE;
                        }
                    }
                }

                ProdOEE.set_MergeCol(0, true);
                ProdOEE.set_MergeCol(1, true);
                ProdOEE.set_MergeCol(2, true);
                ProdOEE.set_MergeCol(3, true);
                ProdOEE.AutoSizeCols();
            }
            else
            {
                //dt = BL.OEEReportNew(TxtMachineCode.Text, DTP1.Text, TxtAccYear.Text, DTP2.Text, "DAyOEEReport");
                ProdOEE.Clear();
                ProdOEE.AllowMerging = AllowMergingEnum.Free;
                ProdOEE.Rows = 0;
                ProdOEE.Rows = 1;
                //ProdOEE.Rows = 2;
                //ProdOEE.FixedRows = 2;
                int ColsCount = 24;
                ProdOEE.Cols = ColsCount;
                ProdOEE.WordWrap = true;

                Double PlannedQty = 0.00, InspectionRejection = 0.00, ProcessRejection1 = 0.00, GoodPartsProduced = 0.00,
                    TotalProduction = 0.00, ToTalAvailable = 0.00, ScheduledDownTime = 0.00, UnScheduledDownTime = 0.00,
                    OperatingTime1 = 0.00, CycleTime1 = 0.00, AvailabilityRate = 0.00, PerformanceRate = 0.00, QualityRate = 0.00, OEE1 = 0.00;

                dt = BL.OEEReportNewram(TxtMachineCode.Text, "", TxtAccYear.Text, "", "DAyOEEReport", DTP1.Text, DTP2.Text, DtAllocateAcc1);

                ProdOEE[0, 0] = "S.No";
                ProdOEE[0, 1] = "DATE";
                ProdOEE[0, 2] = "Machine Name";
                ProdOEE[0, 3] = "Machine Code";
                ProdOEE[0, 4] = "OperatorName";
                ProdOEE[0, 5] = "Shift";
                ProdOEE[0, 6] = "Operation";
                ProdOEE[0, 7] = "Part Name";
                ProdOEE[0, 8] = "Part Number";
                ProdOEE[0, 9] = "Planned Qty";
                ProdOEE[0, 10] = "Setting & Inspection Rejection";
                ProdOEE[0, 11] = "Process Rejection";
                ProdOEE[0, 12] = "Good Parts Produced";
                ProdOEE[0, 13] = "Total Production";
                ProdOEE[0, 14] = "ToTal Available";
                ProdOEE[0, 15] = "Scheduled DownTime";
                ProdOEE[0, 16] = "UnScheduled DownTime";
                ProdOEE[0, 17] = "Operating Time";
                ProdOEE[0, 18] = "CycleTime";
                ProdOEE[0, 19] = "Availability Rate";
                ProdOEE[0, 20] = "Performance Rate";
                ProdOEE[0, 21] = "Quality Rate";
                ProdOEE[0, 22] = "OEE";
                ProdOEE[0, 23] = "Remarks";
                //ProdOEE[0, 22] = "CycleTime";
                //ProdOEE[0, 23] = "OperatorName";

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        ProdOEE.Rows = ProdOEE.Rows + 1;
                        ProdOEE[ProdOEE.Rows - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 1] = Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                        ProdOEE[ProdOEE.Rows - 1, 2] = dt.Rows[i]["MachineName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 3] = dt.Rows[i]["MachineCode"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 4] = dt.Rows[i]["OperatorName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 5] = dt.Rows[i]["Shift"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 6] = dt.Rows[i]["OperationName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 7] = dt.Rows[i]["PartName"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 8] = dt.Rows[i]["CustomerPartNo"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 9] = dt.Rows[i]["PlaningQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 10] = dt.Rows[i]["SettingRejection"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 11] = dt.Rows[i]["ProcessRejection"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 12] = dt.Rows[i]["AcceptQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 13] = dt.Rows[i]["PrdQty"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 14] = dt.Rows[i]["TotalAvalabilityHours"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 15] = dt.Rows[i]["SheduleDowntime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 16] = dt.Rows[i]["UnSheduleDowntime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 17] = dt.Rows[i]["ProdHours"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 18] = dt.Rows[i]["CycleTime"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 19] = dt.Rows[i]["Avaliable"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 20] = dt.Rows[i]["MachineEfficiency"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 21] = dt.Rows[i]["Quality"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 22] = dt.Rows[i]["OEE"].ToString();
                        ProdOEE[ProdOEE.Rows - 1, 23] = dt.Rows[i]["Remarks"].ToString();
                        //ProdOEE[ProdOEE.Rows - 1, 22] = dt.Rows[i]["CycleTime"].ToString();
                        //ProdOEE[ProdOEE.Rows - 1, 23] = dt.Rows[i]["OperatorName"].ToString();

                        if (Convert.ToString(dt.Rows[i]["PlaningQty"]) != "")
                        {
                            PlannedQty = PlannedQty + Convert.ToDouble(dt.Rows[i]["PlaningQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["SettingRejection"]) != "")
                        {
                            InspectionRejection = InspectionRejection + Convert.ToDouble(dt.Rows[i]["SettingRejection"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["ProcessRejection"]) != "")
                        {
                            ProcessRejection1 = ProcessRejection1 + Convert.ToDouble(dt.Rows[i]["ProcessRejection"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["AcceptQty"]) != "")
                        {
                            GoodPartsProduced = GoodPartsProduced + Convert.ToDouble(dt.Rows[i]["AcceptQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["PrdQty"]) != "")
                        {
                            TotalProduction = TotalProduction + Convert.ToDouble(dt.Rows[i]["PrdQty"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["TotalAvalabilityHours"]) != "")
                        {
                            ToTalAvailable = ToTalAvailable + Convert.ToDouble(dt.Rows[i]["TotalAvalabilityHours"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["SheduleDowntime"]) != "")
                        {
                            ScheduledDownTime = ScheduledDownTime + Convert.ToDouble(dt.Rows[i]["SheduleDowntime"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["UnSheduleDowntime"]) != "")
                        {
                            UnScheduledDownTime = UnScheduledDownTime + Convert.ToDouble(dt.Rows[i]["UnSheduleDowntime"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["ProdHours"]) != "")
                        {
                            OperatingTime1 = OperatingTime1 + Convert.ToDouble(dt.Rows[i]["ProdHours"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["CycleTime"]) != "")
                        {
                            CycleTime1 = CycleTime1 + Convert.ToDouble(dt.Rows[i]["CycleTime"].ToString());
                        }

                    }

                    ProdOEE.Rows = ProdOEE.Rows + 1;
                    ProdOEE.set_IsSubtotal(ProdOEE.Rows - 1, true);
                    ProdOEE.set_RowOutlineLevel(ProdOEE.Rows - 1, 0);
                    ProdOEE[ProdOEE.Rows - 1, 0] = "Total:";
                    ProdOEE[ProdOEE.Rows - 1, 9] = PlannedQty.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 10] = InspectionRejection.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 11] = ProcessRejection1.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 12] = GoodPartsProduced.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 13] = TotalProduction.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 14] = ToTalAvailable.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 15] = ScheduledDownTime.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 16] = UnScheduledDownTime.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 17] = OperatingTime1.ToString();
                    ProdOEE[ProdOEE.Rows - 1, 18] = CycleTime1.ToString();
                }

                //for (int c = 9; c < ProdOEE.Cols - 1; c++)
                //{
                //    ProdOEE.Subtotal(AggregateEnum.Sum, 0, -1, c, "Total");
                //    ProdOEE.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //}

                Double AvalabilityHours = 0, TotalAvalabilityHours = 0, SheduleDowntime = 0, TotalSheduleDowntime = 0, SettingREjection = 0, OperatingTime = 0;
                Double UnSheduleDowntime = 0, TotalUnSheduleDowntime = 0, Available = 0, CycleTime = 0, Performance = 0, PrdQty = 0, ProcessRejection = 0, Quality = 0, OEE = 0;
                String TotalAvailable = "";
                String TotalPerformance = "", TotalQuality = "", TotalOEE = "";
                //if (dt.Rows.Count > 0)
                //{
                    for (int d = 9; d < ProdOEE.Cols; d++)
                    {
                        if (Convert.ToString(ProdOEE[0, d]) == "Operating Time")
                        {
                            OperatingTime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Setting & Inspection Rejection")
                        {
                            SettingREjection = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Process Rejection")
                        {
                            ProcessRejection = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "Total Production")
                        {
                            PrdQty = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "CycleTime")
                        {
                            Double DTRows = dt.Rows.Count;
                            CycleTime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            CycleTime = Math.Round((CycleTime / DTRows), 0);
                            (ProdOEE[ProdOEE.Rows - 1, d]) = CycleTime;
                        }
                        if (Convert.ToString(ProdOEE[0, d]) == "ToTal Available")
                        {
                            AvalabilityHours = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalAvalabilityHours += AvalabilityHours;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Scheduled DownTime")
                        {
                            SheduleDowntime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalSheduleDowntime += SheduleDowntime;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "UnScheduled DownTime")
                        {
                            UnSheduleDowntime = Convert.ToDouble(ProdOEE[ProdOEE.Rows - 1, d]);
                            TotalUnSheduleDowntime += UnSheduleDowntime;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Availability Rate")
                        {
                            if (TotalAvalabilityHours + TotalUnSheduleDowntime > 0)
                            {
                                if (((TotalAvalabilityHours + TotalUnSheduleDowntime) - (TotalSheduleDowntime + TotalUnSheduleDowntime)) > 0)
                                {
                                    Available = ((OperatingTime) / (TotalAvalabilityHours - TotalSheduleDowntime)) * 100;
                                    TotalAvailable = Convert.ToString(Math.Round(Available, 0));
                                    TotalAvailable = TotalAvailable + "%";
                                }
                                else
                                {
                                    TotalAvailable = "0%";
                                }
                            }
                            else
                            {
                                TotalAvailable = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalAvailable;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Performance Rate")
                        {
                            if (TotalAvalabilityHours + TotalUnSheduleDowntime > 0)
                            {
                                if (CycleTime > 0)
                                {
                                    if (((TotalAvalabilityHours + TotalUnSheduleDowntime) - (TotalSheduleDowntime + TotalUnSheduleDowntime)) > 0)
                                    {
                                        Performance = ((PrdQty) / ((OperatingTime * 60) / CycleTime)) * 100;
                                        TotalPerformance = Convert.ToString(Math.Round(Performance, 0));
                                        TotalPerformance = TotalPerformance + "%";
                                    }
                                    else
                                    {
                                        TotalPerformance = "0%";
                                    }
                                }
                                else
                                {
                                    TotalPerformance = "0%";
                                }
                            }
                            else
                            {
                                TotalPerformance = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalPerformance;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "Quality Rate")
                        {
                            if (PrdQty > 0)
                            {
                                Quality = ((PrdQty - (ProcessRejection + SettingREjection)) / PrdQty) * 100;
                                TotalQuality = Convert.ToString(Math.Round(Quality, 0));
                                TotalQuality = TotalQuality + "%";
                            }
                            else
                            {
                                TotalQuality = "0%";
                            }
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalQuality;
                        }

                        if (Convert.ToString(ProdOEE[0, d]) == "OEE")
                        {
                            OEE = ((Available / 100) * (Performance / 100) * (Quality / 100)) * 100;
                            TotalOEE = Convert.ToString(Math.Round(OEE, 0));
                            TotalOEE = TotalOEE + "%";
                            ProdOEE[ProdOEE.Rows - 1, d] = TotalOEE;
                        }
                    }

                //}
                ProdOEE.set_MergeCol(0, true);
                ProdOEE.set_MergeCol(1, true);
                ProdOEE.set_MergeCol(2, true);
                ProdOEE.set_MergeCol(3, true);
                ProdOEE.AutoSizeCols();

            }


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

        private void ChktypeAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChktypeAll.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++)
                {
                    ChkProductList.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++)
                {
                    ChkProductList.SetItemChecked(i, false);
                }
            }
        }
    }
}
