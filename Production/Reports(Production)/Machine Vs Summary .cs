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

namespace SWOT_MFG
{
    public partial class MachineVsSummary : Form
    {
        string CurrentData = "";
        String MachineCode = "";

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

        public MachineVsSummary()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            if (CmbType.Text == "Detailed")
            {
                LoadReport();
            }
            else
            {
                CurrentData = "First";
                LoadRpt1(CurrentData);
            }
        }
        private void LoadReport()
        {

            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            DataTable dt3 = new DataTable();
            DataTable dt4 = new DataTable();
            DataTable dt5 = new DataTable();
            DataTable DtDataAcc = new DataTable();
            DataRow DRows = null;
            DataTable DtAllocateAcc = new DataTable();
            DataTable DtDataAcc1 = new DataTable();
            DataRow DRows1 = null;
            DataTable DtAllocateAcc1 = new DataTable();
            DtDataAcc.Columns.Add(new DataColumn("Operation", typeof(String)));
            DtDataAcc1.Columns.Add(new DataColumn("Shift", typeof(String)));

            for (int i = 0; i < ChkListCategory.Items.Count; i++)
            {
                if (ChkListCategory.GetItemChecked(i))
                {
                    string str = (string)ChkListCategory.Items[i];
                    DRows = DtDataAcc.NewRow();
                    DRows["Operation"] = str;
                    DtDataAcc.Rows.Add(DRows);
                    DtAllocateAcc = DtDataAcc;
                }
                else
                {
                    string str = (string)ChkListCategory.Items[i];
                }
            }
            for (int i = 0; i < ChklistShift.Items.Count; i++)
            {
                if (ChklistShift.GetItemChecked(i))
                {
                    string str1 = (string)ChklistShift.Items[i];
                    DRows1 = DtDataAcc1.NewRow();
                    DRows1["Shift"] = str1;
                    DtDataAcc1.Rows.Add(DRows1);
                    DtAllocateAcc1 = DtDataAcc1;
                }
                else
                {
                    string str1 = (string)ChklistShift.Items[i];
                }
            }
            dt = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "Connection", DtDataAcc, "", DtDataAcc1);
            dt1 = BL.SelectMachineVsSumm((Cmbmonth.SelectedIndex + 1).ToString(), TxtYear.Text, "Date", DtDataAcc, "", DtDataAcc1);
            dt2 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "ConnectionData", DtDataAcc, "", DtDataAcc1);
            dt3 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "Time", DtDataAcc, "", DtDataAcc1);
            //GridMacnesum.Rows = 0;
            GridMacnesum.Rows = 2;
            GridMacnesum.FixedRows = 2;
            GridMacnesum.Cols = 3;
            GridMacnesum.FixedCols = 3;

            GridMacnesum[0, 0] = "SL No";
            GridMacnesum[1, 0] = "SL No";
            //GridMacnesum[2, 0] = "SL No";
            //GridMacnesum[3, 0] = "SL No";

            GridMacnesum[0, 1] = "Date";
            GridMacnesum[1, 1] = "Date";
            //GridMacnesum[2, 1] = "Date";
            //GridMacnesum[3, 1] = "Date";

            GridMacnesum[0, 2] = "Days ";
            GridMacnesum[1, 2] = "Days ";
            //GridMacnesum[2, 2] = "Days ";
            //GridMacnesum[3, 2] = "Days ";



            if (dt.Rows.Count > 0)
            {

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridMacnesum.Cols = GridMacnesum.Cols + 1;
                    GridMacnesum[0, GridMacnesum.Cols - 1] = dt.Rows[i]["MachineName"].ToString();
                    GridMacnesum[1, GridMacnesum.Cols - 1] = dt.Rows[i]["MachineName"].ToString();
                  //  GridMacnesum[1, GridMacnesum.Cols - 1] = dt3.Rows[i]["WorkedHours"].ToString();
                }
            }
            GridMacnesum.Cols = GridMacnesum.Cols + 1;
            GridMacnesum[0, GridMacnesum.Cols - 1] = "TOTAL";
            GridMacnesum[1, GridMacnesum.Cols - 1] = "TOTAL";

            //GridMacnesum[GridMacnesum.Cols - 1] = dt.Tables[0].Rows[i]["ScheduleQty"].ToString();
            //totQty = totQty + Convert.ToDouble(dt.Tables[0].Rows[i]["POQty"].ToString());
            //totQty1 = totQty1 + Convert.ToDouble(dt.Tables[0].Rows[i]["ScheduleQty"].ToString());


            int colscount = GridMacnesum.Cols;
            if (dt.Rows.Count > 0)
            {
                for (int l = 0; l < dt1.Rows.Count; l++)
                {
                    GridMacnesum.Rows = GridMacnesum.Rows + 1;
                    GridMacnesum[GridMacnesum.Rows - 1, 0] = l + 1;
                    GridMacnesum[GridMacnesum.Rows - 1, 1] = dt1.Rows[l]["Alldays"].ToString();
                    GridMacnesum[GridMacnesum.Rows - 1, 2] = dt1.Rows[l]["Day"].ToString();
                    if (dt2.Rows.Count > 0)
                    {
                        for (int k = 3; k < colscount; k++)
                        {
                           
                            var Results1 = from row in dt2.AsEnumerable()
                                           //where ((row.Field<string>("MachineName") == Convert.ToString(GrdSummary[0, k])) && (row.Field<string>("RetItemCode") == Convert.ToString(GrdSummary[2, k])) && (row.Field<string>("ProductionDate") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])))
                                           where ((row.Field<string>("MachineName") == Convert.ToString(GridMacnesum[0, k])) && (row.Field<DateTime>("ProductionDate") == Convert.ToDateTime(GridMacnesum[GridMacnesum.Rows - 1, 1])))
                                           select row;
                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GridMacnesum[GridMacnesum.Rows - 1, k] = Convert.ToString(Found1.Rows[0]["WorkedHours"]);


                                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                            }
                            else
                            {
                                // GrdSummary[GrdSummary.Rows - 1, k] = "0.00";
                                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                            }
                        }
                    }



                }
            }
            GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, Color.Lavender);
            //GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdSummary.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            //GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdSummary.Cols - 1, GrdSummary.Rows - 1, GrdSummary.Cols - 1, Color.Lavender);




            //for (int c = 3; c < GrdSummary.Rows - 1; c++)
            //{
            //    GrdSummary.Subtotal(AggregateEnum.Sum, 1, -1, c, "Total");
            //    GrdSummary.SubtotalPosition = SubtotalPositionEnum.BelowData;

            //}
            for (int c = 2; c < GridMacnesum.Cols; c++)
            {
                GridMacnesum.Subtotal(AggregateEnum.Sum, 0, -1, c, "Total");
                GridMacnesum.SubtotalPosition = SubtotalPositionEnum.BelowData;

            }


            //GrdSummary.Cols = GrdSummary.Cols + 1;


            //GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
            //GrdSummary[1, GrdSummary.Cols - 1] = "IN-PROCESS REJECTION PPM";
            //GrdSummary[2, GrdSummary.Cols - 1] = "Rej Qty";
            //GrdSummary.Cols = GrdSummary.Cols + 1;
            //GrdSummary[0, GrdSummary.Cols - 1] = "Monthly Rejection PPM";
            //GrdSummary[1, GrdSummary.Cols - 1] = "IN-PROCESS REJECTION PPM";
            //GrdSummary[2, GrdSummary.Cols - 1] = "PPM";
            //if (dt1.Rows.Count > 0)
            //{
            //    for (int j = 0; j < dt2.Rows.Count; j++)
            //    {
            //        GrdSummary.Rows = GrdSummary.Rows + 1;
            //        GrdSummary[GrdSummary.Rows - 1, 0] = j + 1;
            //        GrdSummary[GrdSummary.Rows - 1, 1] = dt2.Rows[j]["PartCode"].ToString();
            //        GrdSummary[GrdSummary.Rows - 1, 2] = dt2.Rows[j]["itemName"].ToString();
            //        GrdSummary[GrdSummary.Rows - 1, 3] = dt2.Rows[j]["CustomerPartNo"].ToString();
            //        GrdSummary[GrdSummary.Rows - 1, 4] = dt2.Rows[j]["ProdQty"].ToString();
            //        for (int k = 5; k < colscount ; k++)
            //        {

            //            var Results1 = from row in dt1.AsEnumerable()
            //                           where ((row.Field<string>("Operation") == Convert.ToString(GrdSummary[2, k])) && (row.Field<string>("PartCode") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1]))) 
            //                               select row;

            //                DataTable Found1 = new DataTable();
            //                if (Results1.Any())
            //                {
            //                    Found1 = Results1.CopyToDataTable();
            //                }
            //                if (Found1.Rows.Count > 0)
            //                {
            //                    GrdSummary[GrdSummary.Rows - 1, k] = Found1.Rows[0]["RejQty"].ToString();
            //                    GrdSummary.Col = k;
            //                    GrdSummary.Row = GrdSummary.Rows - 1;
            //                    GrdSummary.CellBackColor = Color.LimeGreen;
            //                    GrdSummary.Col = k;
            //                    GrdSummary.Row = GrdSummary.Rows - 1;
            //                    GrdSummary.ForeColor = Color.Red;

            //                }
            //                else
            //                {
            //                    GrdSummary[GrdSummary.Rows - 1, k] = "0.00";

            //                    GrdSummary.Col = k;
            //                    GrdSummary.Row = GrdSummary.Rows - 1;
            //                    GrdSummary.CellBackColor = Color.LightGoldenrodYellow;

            //                }



            //        }
            //        GrdSummary[GrdSummary.Rows - 1, GrdSummary.Cols - 2] = dt2.Rows[j]["RejQty"].ToString();
            //        GrdSummary[GrdSummary.Rows - 1, GrdSummary.Cols - 1] = dt2.Rows[j]["PPM"].ToString();
            //    }
            //}

            //  int PPMcolscount = GrdSummary.Cols;
            //  int PPMRowsscount = GrdSummary.Rows;

            //  GrdSummary.Rows = GrdSummary.Rows + 1;
            //  GrdSummary.Rows = GrdSummary.Rows + 1;

            //  GrdSummary[GrdSummary.Rows - 1, 3] = "PPM Details";
            //  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 4, Color.Yellow);
            //  GrdSummary.Rows = GrdSummary.Rows + 1;
            //  if (dt.Rows.Count > 0)
            //  {

            //      for (int l = 0; l < dt.Rows.Count; l++)
            //      {

            //          GrdSummary.Rows = GrdSummary.Rows + 1;
            //          GrdSummary[GrdSummary.Rows - 1, 3] = dt.Rows[l]["OperationName"].ToString() + "   "+ "PPM";

            //          if (Convert.ToDouble(GrdSummary[PPMRowsscount-1, (5 + l)]) > 0.00)
            //          {

            //              GrdSummary[GrdSummary.Rows - 1, 4] = Math.Round((Convert.ToDouble(GrdSummary[PPMRowsscount-1, (5 + l)]) / Convert.ToDouble(GrdSummary[PPMRowsscount - 1, 4])) * 1000000);
            //          }
            //          else
            //          {
            //              GrdSummary[GrdSummary.Rows - 1, 4] = "0.00";
            //          }
            //          if (l % 2 == 0)
            //          {
            //              GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 4, Color.LawnGreen);
            //          }
            //          else
            //          {
            //              GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, 3, GrdSummary.Rows - 1, 4, Color.LemonChiffon);
            //          }
            //      }
            //  }
            //  //SW.SWRowHeaderNocomp(GrdSummary);
            //  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, PPMRowsscount - 1, 0, PPMRowsscount - 1, GrdSummary.Cols - 1, Color.LightCoral);
            //  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdSummary.Cols - 2, PPMRowsscount - 2, GrdSummary.Cols - 1, Color.LavenderBlush);
            ////  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 10, GrdSummary.Rows - 1, 13, Color.LavenderBlush);
            //  GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 1, PPMRowsscount - 2, 2, Color.LightCyan);
            // GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 17, GrdSummary.Rows - 1, 18, Color.LightCoral);
            GridMacnesum.AutoSizeCols();
            GridMacnesum.set_MergeRow(0, true);
            GridMacnesum.set_MergeRow(1, true);
            GridMacnesum.set_MergeCol(0, true);
            GridMacnesum.set_MergeCol(1, true);
            GridMacnesum.set_MergeCol(2, true);
            for (int j = 0; j < GridMacnesum.Cols; j++)
            {
                GridMacnesum.set_MergeCol(j, true);
            }
           

            GridMacnesum.set_MergeCol(GridMacnesum.Cols - 1, true);
        }
        private void LoadRpt1(String CurrentData)
        {
            if (CurrentData == "First")
            {
                GridMacnesum.Cols = 2;
                GridMacnesum.Rows = 4;
                GridMacnesum.FixedRows = 4;
                GridMacnesum.FixedCols = 0;
                int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), Cmbmonth.SelectedIndex + 1);
                GridMacnesum.Cols = GridMacnesum.Cols + monthDays;
                GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;



                GridMacnesum[2, 0] = "Machine Code";
                GridMacnesum[3, 0] = "Machine Code";

                GridMacnesum[2, 1] = "Worked Hours";
                GridMacnesum[3, 1] = "Worked Hours";
                GridMacnesum.Cols += 1;
                for (int i = 0; i < GridMacnesum.Cols; i++)
                {
                    GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;
                    GridMacnesum[0, i] = SW.strCompanyName.ToUpper();
                    GridMacnesum[1, i] = "Machine Production Month Summary   " + Cmbmonth.Text + '-' + SW.SWDateNow().ToString("yy");

                }
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, GridMacnesum.Rows - 2, 0, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                for (int i = 1; i <= monthDays; i++)
                {
                    GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;
                    GridMacnesum[2, i + 1] = "Dates";
                    //GrdSummary.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GridMacnesum[3, i + 1] = i;
                    GridMacnesum.AutoSizeCols();
                    //GrdSummary.Cols[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                }

                GridMacnesum[3, GridMacnesum.Cols - 1] = "TOTAL";
                GridMacnesum[2, GridMacnesum.Cols - 1] = "TOTAL";

                DataTable dt4 = new DataTable();
                DataTable dt5 = new DataTable();
                DataTable dt6 = new DataTable();
                DataTable DtDataAcc = new DataTable();
                DataRow DRows = null;
                DataTable DtAllocateAcc = new DataTable();
                DtDataAcc.Columns.Add(new DataColumn("Operation", typeof(String)));
                DataTable DtDataAcc1 = new DataTable();
                DataRow DRows1 = null;
                DataTable DtAllocateAcc1 = new DataTable();
                DtDataAcc1.Columns.Add(new DataColumn("Shift", typeof(String)));

                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    if (ChkListCategory.GetItemChecked(i))
                    {
                        string str = (string)ChkListCategory.Items[i];
                        string sp = str;
                        string[] sps;
                        sps = sp.Split("|".ToCharArray());
                        string Locationcode = sps[0];
                        DRows = DtDataAcc.NewRow();
                        DRows["Operation"] = Locationcode;
                        DtDataAcc.Rows.Add(DRows);
                        DtAllocateAcc = DtDataAcc;
                    }
                    else
                    {
                        string str = (string)ChkListCategory.Items[i];
                    }
                }
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    if (ChklistShift.GetItemChecked(i))
                    {
                        string str1 = (string)ChklistShift.Items[i];
                        string sp = str1;
                        string[] sps;
                        sps = sp.Split("|".ToCharArray());
                        string Locationcode = sps[0];
                        DRows1 = DtDataAcc1.NewRow();
                        DRows1["Shift"] = Locationcode;
                        DtDataAcc1.Rows.Add(DRows1);
                        DtAllocateAcc1 = DtDataAcc1;
                    }
                    else
                    {
                        string str1 = (string)ChklistShift.Items[i];
                    }
                }
                dt4 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "MachineSummary", DtDataAcc, "", DtDataAcc1);
                dt5 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "MachineSummaryDetails", DtDataAcc, "", DtDataAcc1);
                dt6 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "Time", DtDataAcc, "", DtDataAcc1);
                if (dt6.Rows.Count > 0)
                {
                    for (int l = 0; l < dt6.Rows.Count; l++)
                    {
                        GridMacnesum.Rows = GridMacnesum.Rows + 1;
                        GridMacnesum[GridMacnesum.Rows - 1, 0] = dt6.Rows[l]["machinecode"].ToString();
                        GridMacnesum[GridMacnesum.Rows - 1, 1] = dt6.Rows[l]["WorkedHours"].ToString();
                        if (dt5.Rows.Count > 0)
                        {
                            for (int k = 2; k < GridMacnesum.Cols; k++)
                            {
                                var Results1 = from row in dt5.AsEnumerable()
                                               where ((row.Field<string>("MachineCode") == (GridMacnesum[GridMacnesum.Rows - 1, 0]).ToString())
                                               && (row.Field<string>("PDAYS") == Convert.ToString(GridMacnesum[3, k])))
                                               select row;
                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    GridMacnesum[GridMacnesum.Rows - 1, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["prdQty"].ToString()));
                                    GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                                }
                                else
                                {
                                    // GrdSummary[GrdSummary.Rows - 1, k] = "0.00";
                                    GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                                }
                            }
                        }
                    }
                }
                GridMacnesum.set_MergeRow(0, true);
                GridMacnesum.set_MergeRow(1, true);
                GridMacnesum.set_MergeRow(2, true);

                GridMacnesum.set_MergeCol(0, true);
                GridMacnesum.set_MergeCol(1, true);
                GridMacnesum.set_MergeCol(GridMacnesum.Cols - 1, true);
                //GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, true);
                //GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 4, 0, GridMacnesum.Rows - 2, 1, Color.LightBlue);
                //GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, Color.PapayaWhip);
                //GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, Color.Black);

                GridMacnesum.AutoSizeCols();
            }
            else
            {
                GridMacnesum.Cols = 4;
                GridMacnesum.Rows = 4;
                GridMacnesum.FixedRows = 4;
                GridMacnesum.FixedCols = 0;
                int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), Cmbmonth.SelectedIndex + 1);
                GridMacnesum.Cols = GridMacnesum.Cols + monthDays;
                GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;


                GridMacnesum[2, 0] = "Machine Code";
                GridMacnesum[0, 1] = "Machine Name";
                GridMacnesum[1, 1] = "Machine Name";
                GridMacnesum[2, 1] = "Machine Name";

                GridMacnesum[0, 2] = "Item Code";
                GridMacnesum[1, 2] = "Item Code";
                GridMacnesum[2, 2] = "Item Code";
                GridMacnesum[0, 3] = "Item Name";
                GridMacnesum[1, 3] = "Item Name";
                GridMacnesum[2, 3] = "Item Name";


                GridMacnesum.Cols += 1;
                for (int i = 0; i < GridMacnesum.Cols; i++)
                {
                    GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;
                    GridMacnesum[0, i] = SW.strCompanyName.ToUpper();
                    GridMacnesum[1, i] = "Machine Production Month Summary   " + Cmbmonth.Text + '-' + SW.SWDateNow().ToString("yy");

                }
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, GridMacnesum.Rows - 2, 0, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                //for (int i = 4; i < GrdSummary.Cols; i++)
                //{
                //    GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                //    GrdSummary[0, i] = Cmbmonth.Text + '-' + SW.SWDateNow().ToString("yy");

                //}
                //GrdSummary.Cols += 1;
                for (int i = 1; i <= monthDays; i++)
                {
                    GridMacnesum.AllowMerging = AllowMergingEnum.FixedOnly;
                    GridMacnesum[2, i + 3] = "Dates";
                    //GrdSummary.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GridMacnesum[3, i + 3] = i;
                    GridMacnesum.AutoSizeCols();
                    //GrdSummary.Cols[i].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                }

                GridMacnesum[2, GridMacnesum.Cols - 1] = "TOTAL";
                GridMacnesum[3, GridMacnesum.Cols - 1] = "TOTAL";

                DataTable dt4 = new DataTable();
                DataTable dt5 = new DataTable();
                DataTable DtDataAcc = new DataTable();
                DataRow DRows = null;
                DataTable DtAllocateAcc = new DataTable();
                DtDataAcc.Columns.Add(new DataColumn("Operation", typeof(String)));

                DataTable DtDataAcc1 = new DataTable();
                DataRow DRows1 = null;
                DataTable DtAllocateAcc1 = new DataTable();
                DtDataAcc1.Columns.Add(new DataColumn("Shift", typeof(String)));

                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    if (ChkListCategory.GetItemChecked(i))
                    {
                        string str = (string)ChkListCategory.Items[i];
                        string sp = str;
                        string[] sps;
                        sps = sp.Split("|".ToCharArray());
                        string Locationcode = sps[0];
                        DRows = DtDataAcc.NewRow();
                        DRows["Operation"] = Locationcode;
                        DtDataAcc.Rows.Add(DRows);
                        DtAllocateAcc = DtDataAcc;
                    }
                    else
                    {
                        string str = (string)ChkListCategory.Items[i];
                    }
                }
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    if (ChklistShift.GetItemChecked(i))
                    {
                        string str1 = (string)ChklistShift.Items[i];
                        string sp = str1;
                        string[] sps;
                        sps = sp.Split("|".ToCharArray());
                        string Locationcode = sps[0];
                        DRows1 = DtDataAcc1.NewRow();
                        DRows1["Shift"] = Locationcode;
                        DtDataAcc1.Rows.Add(DRows1);
                        DtAllocateAcc1 = DtDataAcc1;
                    }
                    else
                    {
                        string str1 = (string)ChklistShift.Items[i];
                    }
                }
                dt4 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "MachineMonthwiseSecond", DtDataAcc, MachineCode, DtDataAcc1);
                dt5 = BL.SelectMachineVsSumm(Cmbmonth.Text, TxtYear.Text, "MachineMonthwiseDetailedSecond", DtDataAcc, MachineCode, DtDataAcc1);
                if (dt4.Rows.Count > 0)
                {
                    for (int l = 0; l < dt4.Rows.Count; l++)
                    {
                        GridMacnesum.Rows = GridMacnesum.Rows + 1;
                        GridMacnesum[GridMacnesum.Rows - 1, 0] = dt4.Rows[l]["MachineCode"].ToString();
                        GridMacnesum[GridMacnesum.Rows - 1, 1] = dt4.Rows[l]["MachineName"].ToString();
                        GridMacnesum[GridMacnesum.Rows - 1, 2] = dt4.Rows[l]["RetItemCode"].ToString();
                        GridMacnesum[GridMacnesum.Rows - 1, 3] = dt4.Rows[l]["RetItemName"].ToString();
                        if (dt5.Rows.Count > 0)
                        {
                            for (int k = 4; k < GridMacnesum.Cols; k++)
                            {
                                var Results1 = from row in dt5.AsEnumerable()
                                               where ((row.Field<string>("MachineCode") == (GridMacnesum[GridMacnesum.Rows - 1, 0]).ToString())
                                               && (row.Field<string>("RetItemCode") == (GridMacnesum[GridMacnesum.Rows - 1, 2]).ToString())
                                               && (row.Field<string>("PDAYS") == Convert.ToString(GridMacnesum[3, k])))
                                               select row;
                                DataTable Found1 = new DataTable();
                                if (Results1.Any())
                                {
                                    Found1 = Results1.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    GridMacnesum[GridMacnesum.Rows - 1, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["prdQty"]), 0).ToString();
                                    GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                                }
                                else
                                {
                                    // GrdSummary[GrdSummary.Rows - 1, k] = "0.00";
                                    GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridMacnesum.Rows - 1, k, GridMacnesum.Rows - 1, k, Color.White);
                                }
                            }
                        }
                    }
                }
                GridMacnesum.set_MergeRow(0, true);
                GridMacnesum.set_MergeRow(1, true);
                GridMacnesum.set_MergeRow(2, true);

                GridMacnesum.set_MergeCol(0, true);
                GridMacnesum.set_MergeCol(1, true);
                GridMacnesum.set_MergeCol(2, true);
                GridMacnesum.set_MergeCol(3, true);
                GridMacnesum.set_MergeCol(GridMacnesum.Cols - 1, true);
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, true);
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 4, 0, GridMacnesum.Rows - 2, 3, Color.LightBlue);
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, Color.PapayaWhip);
                GridMacnesum.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, 4, GridMacnesum.Cols - 1, GridMacnesum.Rows - 1, GridMacnesum.Cols - 1, Color.Black);

                GridMacnesum.AutoSizeCols();
            }

        }

       
        private void BtnExprt_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridMacnesum.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void MachineVsSummary_Load(object sender, EventArgs e)
        {
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            CategoryList();
            CategoryShift();
            ChkCategoryAll.Checked = true;
            ChkAllShift.Checked = true;
            CmbType.Text = "Detailed";
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}

      
        }
        private void CategoryShift()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "SHIFT", DtTmp, dt, dt);
            if (dt45.Rows.Count > 0)
            {
                ChklistShift.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChklistShift.Items.Add(dt45.Rows[i]["ShiftName"].ToString());
                }
            }
        }
        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "Machine", DtTmp, DtTmp, dt);
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["MachineName"].ToString());
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            CmbType.Text = "Detailed";
            GridMacnesum.Rows = 1;
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            for (int i = 0; i < ChklistShift.Items.Count; i++)
            {
                ChklistShift.SetItemChecked(i, false);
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

        private void ChkAllShift_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAllShift.Checked == true)
            {
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    ChklistShift.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChklistShift.Items.Count; i++)
                {
                    ChklistShift.SetItemChecked(i, false);
                }
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("FromDate", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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
                TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

      
    }
}
