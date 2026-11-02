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
    public partial class FrmMeterReadingReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt = new DataTable();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmMeterReadingReport()
        {
            InitializeComponent();
        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            if (cmbtype.Text == "")
            {
                MessageBox.Show("Type Should not be empty");
                return;
            }
            if (CmbMonth.Text == "")
            {
                MessageBox.Show("Month Should not be empty");
                return;
            }
            if (cmbtype.Text == "Compressor")
            {
                compressor();
            }
            if (cmbtype.Text == "Water")
            {
                Water();
            }
            if (cmbtype.Text == "EB/Diesel")
            {
                EBDiesel();
            }
            if (cmbtype.Text == "Consumption")
            {
                if (txtassertcode.Text != "")
                {
                    DieselConsumption();
                }
                else
                {
                    MessageBox.Show("AssertCode Should Not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txtassertcode.Focus();
                }
            }
          
       
        }
        public void EBDiesel()
        {
            this.GrdMeter.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataTable Dt3 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdMeter.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdMeter.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdMeter.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdMeter.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            GrdMeter.Rows.Count = 2;
            GrdMeter.Rows.Fixed = 2;
            GrdMeter.Cols.Fixed = 2;
            GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdMeter[1, 0] = "Date";
            GrdMeter.Cols[0].Width = 100;
            GrdMeter[1, 1] = "Day";
            GrdMeter.Cols[1].Width = 100;
            int MonthNo = CmbMonth.SelectedIndex + 1;
            //Dt2 = BL.meterReading(txtentryNo.Text, TxtItemCode.Text, Convert.ToString(MonthNo), TxtYear.Text, TxtLocationCode.Text, "EB", cmbtype.Text);
            Dt2 = BL.meterReading("", "", "", "", "", "EB", "");
            Dt3 = BL.meterReading("", "", Convert.ToString(MonthNo), TxtYear.Text, "", "Date", "");
            GrdMeter.Cols.Count = 17;
            GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdMeter[1, 2] = "Mins";
            //GrdMeter.Cols[2].Width = 140;
            GrdMeter[1, 3] = "Hrs";
           // GrdMeter.Cols[3].Width = 140;
            GrdMeter[1, 4] = "Eb Hrs";
            //GrdMeter.Cols[4].Width = 100;
            GrdMeter[1, 5] = "Initial";
           // GrdMeter.Cols[5].Width = 100;
            GrdMeter[1, 6] = "Final";
           // GrdMeter.Cols[6].Width = 100;
            GrdMeter[1, 7] = "Difference";
            //GrdMeter.Cols[7].Width = 100;
            GrdMeter[1, 8] = "EB UNITS";
            //GrdMeter.Cols[8].Width = 140;
            GrdMeter[1, 9] = "PER DAY COST";
            //GrdMeter.Cols[9].Width = 170;
            GrdMeter[1, 10] = "DG Min";
            //GrdMeter.Cols[9].Width = 140;
            GrdMeter[1, 11] = "DG HRS";
            //GrdMeter.Cols[10].Width = 100;
            GrdMeter[1, 12] = "DG Initial";
            //GrdMeter.Cols[11].Width = 100;
            GrdMeter[1, 13] = "DG Final";
            //GrdMeter.Cols[12].Width = 100;
            GrdMeter[1, 14] = "Difference";
            //GrdMeter.Cols[13].Width = 100;
            GrdMeter[1, 15] = "DG units";
            //GrdMeter.Cols[14].Width = 100;
            GrdMeter[1, 16] = "Total units";
            //GrdMeter.Cols[15].Width = 100;

            GrdMeter[0, 0] = "Date";
            GrdMeter.Cols[0].Width = 140;
            GrdMeter[0, 1] = "Day";
            GrdMeter.Cols[1].Width = 140;

            GrdMeter[0, 2] = "EB";
            //GrdMeter.Cols[2].Width = 140;
            GrdMeter[0, 3] = "EB";
           // GrdMeter.Cols[3].Width = 140;
            GrdMeter[0, 4] = "EB";
           // GrdMeter.Cols[4].Width = 100;
            GrdMeter[0, 5] = "EB";
           // GrdMeter.Cols[5].Width = 100;
            GrdMeter[0, 6] = "EB";
            //GrdMeter.Cols[6].Width = 100;
            GrdMeter[0, 7] = "EB";
            //GrdMeter.Cols[7].Width = 100;
            GrdMeter[0, 8] = "EB";
            //GrdMeter.Cols[8].Width = 100;
            GrdMeter[0, 9] = "EB";
           // GrdMeter.Cols[9].Width = 140;
            GrdMeter[0, 10] = "DIESEL GENERATOR";
            //GrdMeter.Cols[10].Width = 140;
            GrdMeter[0, 11] = "DIESEL GENERATOR";
            //GrdMeter.Cols[11].Width = 100;
            GrdMeter[0, 12] = "DIESEL GENERATOR";
           // GrdMeter.Cols[12].Width = 100;
            GrdMeter[0, 13] = "DIESEL GENERATOR";
            //GrdMeter.Cols[13].Width = 100;
            GrdMeter[0, 14] = "DIESEL GENERATOR";
            //GrdMeter.Cols[14].Width = 100;
            GrdMeter[0, 15] = "DIESEL GENERATOR";
           // GrdMeter.Cols[15].Width = 100;
            GrdMeter[0, 16] = "DIESEL GENERATOR";
            //GrdMeter.Cols[16].Width = 100;
            GrdMeter.Rows[0].Style = fixedColor;
            GrdMeter.Rows[0].Style = fixedForeColor;
          
            int k = 0;

            Double TotMin = 0, Hrs = 0, Initial = 0, Final = 0, Difference = 0, EBUNITS = 0, DTotalMins = 0, DHrs = 0,
                DInitial = 0, DFinal = 0, DDifference = 0, DEBUNITS = 0, Totalunits = 0, EBHrs = 0;


            for (int y = 0; y < Dt3.Rows.Count; y++)
            {
                GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                GrdMeter[GrdMeter.Rows.Count - 1, 0] = Convert.ToDateTime(Dt3.Rows[y]["AllDays"].ToString());
                GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt3.Rows[y]["Day"].ToString();
                k = k + 1;
                int CRNo = 2;
                for (int m = 0; m < Dt2.Rows.Count; m++)
                {
                    var Results = from Row in Dt2.AsEnumerable()
                                  where
                                  Row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdMeter[k + 1, 0].ToString())
                                  select Row;
                    DataTable Found1 = new DataTable();
                    if (Results.Any())
                    {
                        Found1 = Results.CopyToDataTable();
                    }
                    if (Found1.Rows.Count > 0)
                    {
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = "1440";
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = "24";
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = Found1.Rows[0]["Initial"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = Found1.Rows[0]["Final"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 5] = Found1.Rows[0]["Difference"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 6] = Found1.Rows[0]["EBUNITS"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 7] = Found1.Rows[0]["PerDayCost"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 8] = Found1.Rows[0]["DTotalMins"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 9] = Found1.Rows[0]["DHrs"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 10] = Found1.Rows[0]["DInitial"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 11] = Found1.Rows[0]["DFinal"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 12] = Found1.Rows[0]["DDifference"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 13] = Found1.Rows[0]["DEBUNITS"].ToString();
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 14] = Convert.ToDouble(Found1.Rows[0]["EBUNITS"].ToString()) + Convert.ToDouble(Found1.Rows[0]["DEBUNITS"].ToString());
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1]) - Convert.ToDouble(Found1.Rows[0]["DHrs"].ToString());

                        //TotMin = TotMin + Convert.ToDouble(Found1.Rows[0]["TotalMins"]);
                        //Hrs = Hrs + Convert.ToDouble(Found1.Rows[0]["Hrs"]);
                        //Initial = Initial + Convert.ToDouble(Found1.Rows[0]["Initial"]);
                        //Final = Final + Convert.ToDouble(Found1.Rows[0]["Final"]);
                        //Difference = Difference + Convert.ToDouble(Found1.Rows[0]["Difference"]);
                        //EBUNITS = EBUNITS + Convert.ToDouble(Found1.Rows[0]["EBUNITS"]);
                        //DTotalMins = DTotalMins + Convert.ToDouble(Found1.Rows[0]["DTotalMins"]);
                        //DHrs = DHrs + Convert.ToDouble(Found1.Rows[0]["DHrs"]);
                        //DInitial = DInitial + Convert.ToDouble(Found1.Rows[0]["DInitial"]);
                        //DFinal = DFinal + Convert.ToDouble(Found1.Rows[0]["DFinal"]);
                        //DDifference = DDifference + Convert.ToDouble(Found1.Rows[0]["DDifference"]);
                        //DEBUNITS = DEBUNITS + Convert.ToDouble(Found1.Rows[0]["DEBUNITS"]);
                        //Totalunits = Totalunits + (Convert.ToDouble(Found1.Rows[0]["EBUNITS"].ToString()) + Convert.ToDouble(Found1.Rows[0]["DEBUNITS"].ToString()));
                        //EBHrs = EBHrs + (Convert.ToDouble(Found1.Rows[0]["Hrs"].ToString()) - Convert.ToDouble(Found1.Rows[0]["DHrs"].ToString()));
                        
                    }
                    else
                    {
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 5] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 6] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 7] = 0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 8] =0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 9] =0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 10]=0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 11]=0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 12]=0.00;
                        GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 13] = 0.00;
                       
                    }
                }
            }
            //GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;

            //GrdMeter[GrdMeter.Rows.Count - 1, 2] = TotMin.ToString();

            //GrdMeter[GrdMeter.Rows.Count - 1, 3] = Hrs.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 5] = Initial.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 6] = Final.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 7] = Difference.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 8] = EBUNITS.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 9] = DTotalMins.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 10] = DHrs.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 11] = DInitial.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 12] = DFinal.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 13] = DDifference.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 14] = DEBUNITS.ToString();

            //GrdMeter[GrdMeter.Rows.Count - 1, 15] = Totalunits.ToString();
            //GrdMeter[GrdMeter.Rows.Count - 1, 4] = EBHrs.ToString();
       
            GrdMeter.Subtotal(AggregateEnum.Clear);
            for (int c = 2; c <= GrdMeter.Cols.Count - 1; c++)
            {
               
                GrdMeter.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                GrdMeter.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
            GrdMeter[GrdMeter.Rows.Count - 1, 1] = "TOTAL";

            GrdMeter.Cols[3].AllowMerging = false;
            GrdMeter.Cols[0].AllowMerging = true;
            GrdMeter.Cols[1].AllowMerging = true;
            //GrdMeter.Cols[2].AllowMerging = true;
            GrdMeter.Rows[0].AllowMerging = true;
            GrdMeter.Rows[1].AllowMerging = true;
            GrdMeter.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMeter.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        }
        public void compressor()
        {
            this.GrdMeter.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            DataTable Dt2 = new DataTable();
            DataTable Dt3 = new DataTable();
            CellStyle cs = GrdMeter.Styles.Add("Second");
            cs.Font = new Font(GrdMeter.Font, FontStyle.Bold);
             
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdMeter.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdMeter.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdMeter.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdMeter.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            GrdMeter.Rows.Count = 3;
            GrdMeter.Rows.Fixed = 3;
            GrdMeter.Cols.Fixed = 2;
        
            GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdMeter[2, 0] = "Date";
            GrdMeter.Cols[0].Width = 100;
            GrdMeter[2, 1] = "Day";
            GrdMeter.Cols[1].Width = 100;
            GrdMeter[1, 0] = "Date";
            GrdMeter.Cols[0].Width = 100;
            GrdMeter[1, 1] = "Day";
            GrdMeter.Cols[1].Width = 100;
            GrdMeter[0, 0] = "Date";
            GrdMeter.Cols[0].Width = 100;
            GrdMeter[0, 1] = "Day";
            GrdMeter.Cols[1].Width = 100;

           
            int MonthNo = CmbMonth.SelectedIndex + 1;
            Dt1 = BL.meterReading( "",TxtItemCode.Text, Convert.ToString(MonthNo), TxtYear.Text, "", "Compressor", "");
            Dt2 = BL.meterReading(txtentryNo.Text, TxtItemCode.Text, Convert.ToString(MonthNo), TxtYear.Text, TxtLocationCode.Text, "BtnProcess1", cmbtype.Text);
            Dt3 = BL.meterReading("", "", Convert.ToString(MonthNo), TxtYear.Text, "", "Date", "");
            GrdMeter.Cols.Count =  (6 * (Dt1.Rows.Count)) + 2;
            int j = 0;
            for (int i = 0; i < Dt1.Rows.Count; i++)
            {
                GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdMeter[2, 2 + j] = "Initial Running Hrs";
                //GrdMeter.Cols[2 + j].Width = 140;
                GrdMeter[2, 3 + j] = "Final Running Hrs";
                //GrdMeter.Cols[3 + j].Width = 140;
                GrdMeter[2, 4 + j] = "Running Day";
                //GrdMeter.Cols[4 + j].Width = 100;
                GrdMeter[2, 5 + j] = "Initial Load Hrs";
                //GrdMeter.Cols[5 + j].Width = 100;
                GrdMeter[2, 6 + j] = "Final Load Hrs";
               // GrdMeter.Cols[6 + j].Width = 100;
                GrdMeter[2, 7 + j] = "LoadDay";
                //GrdMeter.Cols[7 + j].Width = 100;

                //GrdMeter[1, 0 + j] = Dt1.Rows[i]["MeterType"].ToString() + "-" + Dt1.Rows[i]["ItemCode"].ToString();
                //GrdMeter.Cols[0 + j].Width = 100;
                //GrdMeter[1, 1 + j] = Dt1.Rows[i]["MeterType"].ToString() + "-" + Dt1.Rows[i]["ItemCode"].ToString();
                //GrdMeter.Cols[1 + j].Width = 100;
                GrdMeter[1, 2 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
               // GrdMeter.Cols[2 + j].Width = 100;
                GrdMeter[1, 3 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
                //GrdMeter.Cols[3 + j].Width = 100;
                GrdMeter[1, 4 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
                //GrdMeter.Cols[4 + j].Width = 100; 
                GrdMeter[1, 5 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
                //GrdMeter.Cols[5 + j].Width = 100; 
                GrdMeter[1, 6 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
                //GrdMeter.Cols[6 + j].Width = 100; 
                GrdMeter[1, 7 + j] = Dt1.Rows[i]["ItemCode"].ToString() + "-" + Dt1.Rows[i]["ItemName"].ToString();
                //GrdMeter.Cols[7 + j].Width = 100;
                j = 6 + j;
            }

                for (int i = 2; i < GrdMeter.Cols.Count; i++)
                {
                    GrdMeter[0, i] = "COMPRESSOR  DATA FOR THE MONTH OF JUNE - 2017";
                    //GrdMeter[1, i] = "COMPRESSOR - 1";
                    //GrdMeter.Rows[1].Style = fixedColor;
                    GrdMeter.Rows[0].Style = fixedColor;
                    //GrdMeter.Rows[1].Style = fixedForeColor;
                    GrdMeter.Rows[0].Style = fixedForeColor;

                }

                int k = 1;
                for (int y = 0; y < Dt3.Rows.Count; y++)
                {

                    GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                    GrdMeter[GrdMeter.Rows.Count - 1, 0] = Convert.ToDateTime(Dt3.Rows[y]["AllDays"].ToString());
                    GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt3.Rows[y]["Day"].ToString();

                    k = k + 1; 
                    int CRNo = 2;

                    for (int m = 0; m < Dt1.Rows.Count; m++)
                    {

                        var Results = from Row in Dt2.AsEnumerable()
                                      where Row.Field<string>("Code") == Convert.ToString(GrdMeter[1, CRNo].ToString()) &&
                                      Row.Field<DateTime>("Date") == Convert.ToDateTime(GrdMeter[k + 1, 0].ToString())
                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = Found1.Rows[0]["Initial Load Hrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = Found1.Rows[0]["Final Load Hrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = Found1.Rows[0]["LoadDay"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = Found1.Rows[0]["Initial Running Hrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = Found1.Rows[0]["Final Running Hrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 5] = Found1.Rows[0]["Running Day"].ToString();
                            CRNo = CRNo + 6;

                        }
                        else
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 5] = 0.00;
                            CRNo = CRNo + 6;
                        }
                    }


                    //GrdMeter.Subtotal(AggregateEnum.Sum, 0, -1, 14, "Total Qty");
                    //GrdMeter.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Total Qty");
                    //GrdMeter.Subtotal(AggregateEnum.Sum, 0, -1, 16, "Total Qty");

                }
             




////////////////////////////////


                ////for (int y = 0; y < Dt3.Rows.Count; y++)
                ////{
                ////    GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                ////    GrdMeter[GrdMeter.Rows.Count - 1, 0] = Convert.ToDateTime(Dt3.Rows[y]["AllDays"].ToString());
                ////    GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt3.Rows[y]["Day"].ToString();
                ////}


                ////double a = 0, l = 0, u = 0, s = 0;
                //////for (int b = 0; b < Dt2.Rows.Count; b++)
                //////{
                ////    //GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;  
                ////      //GrdMeter[GrdMeter.Rows.Count - 1, 0] = Dt2.Rows[b]["Date"].ToString();
                ////   // GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt2.Rows[b]["Day"].ToString();
                  
                ////    for (int k = 2; k < Dt3.Rows.Count ; k++)
                ////    {
                ////        for (int b = 3; b < GrdMeter.Cols.Count; b++)
                ////        {
                ////            var Results = from Row in Dt2.AsEnumerable()
                ////                          where Row.Field<string>("Code") == Convert.ToString(GrdMeter[1, b].ToString()) &&
                ////                          Row.Field<DateTime>("Date") == Convert.ToDateTime(GrdMeter[k + 1, 0]) &&
                ////                          Row.Field<string>("Day") == Convert.ToString(GrdMeter[k + 1, 1])
                ////                          select Row;
                ////            DataTable Found1 = new DataTable();
                ////            if (Results.Any())
                ////            {
                ////                Found1 = Results.CopyToDataTable();
                ////            }
                ////            if (Found1.Rows.Count > 0)
                ////            {
                ////                int p = 2;
                ////                for (int g = 0; g < Found1.Rows.Count; g++)
                ////                {
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p ] = Found1.Rows[g]["Initial Running Hrs"].ToString();
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p+1] = Found1.Rows[g]["Final Running Hrs"].ToString();
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p+2] = Found1.Rows[g]["Running Day"].ToString();
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p+3 ] = Found1.Rows[g]["Initial Load Hrs"].ToString();
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p+4] = Found1.Rows[g]["Final Load Hrs"].ToString();
                ////                    GrdMeter[GrdMeter.Rows.Count - Dt3.Rows.Count, p+5 ] = Found1.Rows[g]["LoadDay"].ToString();
                ////                    p = p + 6;
                ////                }
                ////            }
                ////            else
                ////            {
                ////                GrdMeter[GrdMeter.Rows.Count - 1, b] = "0.00";
                ////            }
                ////        }
                ////    }
            ////////////////////////////////////////////


                    //GrdMeter[GrdMeter.Rows.Count - 1, 2] = Dt2.Rows[b]["starttime"].ToString();
                    //GrdMeter[GrdMeter.Rows.Count - 1, 3] = Dt2.Rows[b]["endtime"].ToString();
                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 2])))
                    //{
                    //    a = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 2]);
                    //}
                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 3])))
                    //{
                    //    l = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 3]);
                    //}
                    //GrdMeter[GrdMeter.Rows.Count - 1, 4] = l - b;

                    //GrdMeter[GrdMeter.Rows.Count - 1, 5] = Dt2.Rows[b]["StartReading"].ToString();
                    //GrdMeter[GrdMeter.Rows.Count - 1, 6] = Dt2.Rows[b]["EndReading"].ToString();

                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 5])))
                    //{
                    //    u= Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 5]);
                    //}
                    //if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 6])))
                    //{
                    //    s = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 6]);
                    //}
                    //GrdMeter[GrdMeter.Rows.Count - 1, 7] = s - u;

                //}
                GrdMeter.Subtotal(AggregateEnum.Clear);
                for (int c = 2; c <= GrdMeter.Cols.Count - 1; c++)
                {

                    GrdMeter.Subtotal(AggregateEnum.Sum,1, -1, c, "GrandTotal");
                    GrdMeter.SubtotalPosition = SubtotalPositionEnum.BelowData;
                }
                GrdMeter[GrdMeter.Rows.Count - 1, 1] = "TOTAL";
                GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                GrdMeter[GrdMeter.Rows.Count - 1, 1] = "Average/Day";
                for (int d = 2; d <= GrdMeter.Cols.Count - 1; d++)
                {
                    if (Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 2, d]) != 0)
                    {
                        GrdMeter[GrdMeter.Rows.Count - 1, d] = Math.Round(Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 2, d]) / 24);
                    }
                    else
                    {
                        GrdMeter[GrdMeter.Rows.Count - 1, d] = 0;
                    }
                }



            GrdMeter.Rows[2].Style = fixedColor;
            GrdMeter.Rows[2].Style = fixedForeColor;
            GrdMeter.Cols[3].AllowMerging = false;
            GrdMeter.Cols[0].AllowMerging = true;
            GrdMeter.Cols[1].AllowMerging = true;
           // GrdMeter.Cols[2].AllowMerging = true;
            GrdMeter.Rows[0].AllowMerging = true;
            GrdMeter.Rows[1].AllowMerging = true;
            GrdMeter.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMeter.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdMeter.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdMeter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, GrdMeter.Cols - 1, true);
        }
        public void DMConsumption()
        {
            GrdMeter.Clear();
            this.GrdMeter.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdMeter.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdMeter.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdMeter.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdMeter.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            GrdMeter.Rows.Count = 1;
            GrdMeter.Rows.Fixed = 1;
            GrdMeter.Cols.Fixed = 2;
            GrdMeter.Cols.Count = 7;
            int MonthNo = CmbMonth.SelectedIndex + 1;
            Dt = BL.meterReading(txtentryNo.Text, TxtItemCode.Text, Convert.ToString(MonthNo), TxtYear.Text, TxtLocationCode.Text, "Consumption", cmbtype.Text);
            Dt1 = BL.meterReading("", "", Convert.ToString(MonthNo), TxtYear.Text, "", "Date", "");
            if (Dt.Rows.Count > 0)
            {
                if (cmbtype.Text != "")
                {
                    GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdMeter[0, 0] = "DATE";
                    GrdMeter.Cols[0].Width = 100;
                    GrdMeter[0, 1] = "Days";
                    GrdMeter.Cols[1].Width = 100;
                    GrdMeter[0, 2] = "Opening Stock";
                    GrdMeter[0, 3] = "Water Filled";
                    GrdMeter[0, 4] = "Total Qty";
                    GrdMeter[0, 5] = "Closing";
                    GrdMeter[0, 6] = "Consumption";
                }
                double s = 0, e = 0, X = 0;
                int k = 0;
                for (int y = 0; y < Dt1.Rows.Count; y++)
                {
                    GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                    GrdMeter[GrdMeter.Rows.Count - 1, 0] = Dt1.Rows[y]["AllDays"].ToString();
                    GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt1.Rows[y]["Day"].ToString();

                    int CRNo = 2;
                    k = k + 1;
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        var Results = from Row in Dt.AsEnumerable()
                                      where
                                     Row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdMeter[k, 0].ToString())
                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = Found1.Rows[0]["Opening"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = Found1.Rows[0]["InValue"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = Found1.Rows[0]["out"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = Found1.Rows[0]["Closing"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = Found1.Rows[0]["Consumption"].ToString();
                            //k = k + 1;

                        }
                        else
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = 0.00;
                           // k = k + 1;
                        }
                    }
                }
            }
            GrdMeter.Subtotal(AggregateEnum.Clear);
            for (int c = 2; c <= GrdMeter.Cols.Count - 1; c++)
            {

                GrdMeter.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                GrdMeter.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
            GrdMeter[GrdMeter.Rows.Count - 1, 1] = "TOTAL";

        }
        public void DieselConsumption()
        {
            GrdMeter.Clear();
            this.GrdMeter.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdMeter.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdMeter.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdMeter.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdMeter.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            GrdMeter.Rows.Count = 1;
            GrdMeter.Rows.Fixed = 1;
            GrdMeter.Cols.Fixed = 2;
            GrdMeter.Cols.Count = 7;
            int MonthNo = CmbMonth.SelectedIndex + 1;
            Dt = BL.meterReading(txtentryNo.Text, txtassertcode.Text, Convert.ToString(MonthNo),TxtYear.Text, TxtLocationCode.Text, "Consumption", cmbtype.Text);
            Dt1 = BL.meterReading("", "", Convert.ToString(MonthNo), TxtYear.Text, "", "Date", "");
            if (Dt.Rows.Count > 0)
            {
                if (cmbtype.Text != "")
                {
                    GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdMeter[0, 0] = "DATE";
                    GrdMeter.Cols[0].Width = 100;
                    GrdMeter[0, 1] = "Days";
                    GrdMeter.Cols[1].Width = 100;
                    GrdMeter[0, 2] = "Opening Stock";
                    GrdMeter[0, 3] = "Fuel Filled";
                    GrdMeter[0, 4] = "Total Qty";
                    GrdMeter[0, 5] = "Closing";
                    GrdMeter[0, 6] = "Consumption";
                }
                double s = 0, e = 0, X = 0;
                int k = 0;
                for (int y = 0; y < Dt1.Rows.Count; y++)
                {
                    GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                    GrdMeter[GrdMeter.Rows.Count - 1, 0] = Dt1.Rows[y]["AllDays"].ToString();
                    GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt1.Rows[y]["Day"].ToString();
                   
                    int CRNo = 2;
                    k = k + 1;
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        var Results = from Row in Dt.AsEnumerable()
                                      where
                                     Row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdMeter[k ,0].ToString())
                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = Found1.Rows[0]["Opening"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = Found1.Rows[0]["InValue"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = Found1.Rows[0]["out"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = Found1.Rows[0]["Closing"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = Found1.Rows[0]["Consumption"].ToString();
                            //k = k + 1;

                        }
                        else
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = 0.00;
                            //k = k + 1;
                        }
                    }
                }
            }
            GrdMeter.Subtotal(AggregateEnum.Clear);
            for (int c = 2; c <= GrdMeter.Cols.Count - 1; c++)
            {

                GrdMeter.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                GrdMeter.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
            GrdMeter[GrdMeter.Rows.Count - 1, 1] = "TOTAL";

        }
        public void Water()
        {
            GrdMeter.Clear();
            this.GrdMeter.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdMeter.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdMeter.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdMeter.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdMeter.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdMeter.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            GrdMeter.Rows.Count = 2;
            GrdMeter.Rows.Fixed = 2;
            GrdMeter.Cols.Fixed = 2;
            GrdMeter.Cols.Count = 7;
            int MonthNo = CmbMonth.SelectedIndex + 1;
            Dt = BL.meterReading(txtentryNo.Text, TxtItemCode.Text, Convert.ToString(MonthNo), TxtYear.Text, TxtLocationCode.Text, "BtnProcess", cmbtype.Text);
            Dt1 = BL.meterReading("", "", Convert.ToString(MonthNo), TxtYear.Text, "", "Date", "");
            if (Dt.Rows.Count > 0)
            {
                if (cmbtype.Text != "")
                {
                    GrdMeter.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdMeter[1, 0] = "DATE";
                    GrdMeter.Cols[0].Width = 100;
                    GrdMeter[1, 1] = "Days";
                    GrdMeter.Cols[1].Width = 100;
                    GrdMeter[1, 2] = "Initial";
                    //GrdMeter.Cols[2].Width = 100;
                    GrdMeter[1, 3] = "Final";
                   // GrdMeter.Cols[3].Width = 100;
                    //GrdMeter[1, 4] = "Diff";
                    //GrdMeter.Cols[4].Width = 100;
                    //GrdMeter[1, 5] = "Consumption";
                    //GrdMeter.Cols[5].Width = 100;
                    //GrdMeter[1, 6] = "Cumulative Consumption";
                    //GrdMeter.Cols[6].Width = 250;

                    GrdMeter[0, 0] = "DATE";
                    GrdMeter.Cols[0].Width = 100;
                    GrdMeter[0, 1] = "Days";
                    GrdMeter.Cols[1].Width = 100;
                    GrdMeter[0, 2] = "Meter Readings";
                    //GrdMeter.Cols[2].Width = 250;
                    GrdMeter[0, 3] = "Meter Readings";
                    //GrdMeter.Cols[3].Width = 200;
                    GrdMeter[1, 4] = "Diff";
                    //GrdMeter.Cols[4].Width = 100;
                    GrdMeter[1, 5] = "Consumption ";
                    //GrdMeter.Cols[5].Width = 200;
                    GrdMeter[1, 6] = "Cumulative Consumption";
                    GrdMeter.Cols[6].Width = 250;

                    //GrdMeter[1, 4] = "Diff";
                    //GrdMeter.Cols[4].Width = 100;
                    //GrdMeter[1, 5] = "Consumption ";
                    //GrdMeter.Cols[5].Width = 200;
                    //GrdMeter[1, 6] = "Cumulative Consumption";
                    //GrdMeter.Cols[6].Width = 250;

                    //for (int i = 0; i < GrdMeter.Cols.Count; i++)
                    //{
                    //    GrdMeter[0, i] = "PLANT WATER READING FOR THE DAY OF - JUNE- 17";
                    //    //GrdMeter[1, i] = "COMPRESSOR - 1";
                    //    //GrdMeter.Rows[1].Style = fixedColor;
                    //    GrdMeter.Rows[0].Style = fixedColor;
                    //    //GrdMeter.Rows[1].Style = fixedForeColor;
                    //    GrdMeter.Rows[0].Style = fixedForeColor;

                    //}
                }
                //GrdMeter.Rows[2].Style = fixedColor;
                //GrdMeter.Rows[2].Style = fixedForeColor;
                GrdMeter.Cols[0].AllowMerging = true;
                GrdMeter.Cols[1].AllowMerging = true;
                //GrdMeter.Cols[2].AllowMerging = true;

                GrdMeter.Cols[4].AllowMerging = true;
                GrdMeter.Cols[5].AllowMerging = true;
                GrdMeter.Cols[6].AllowMerging = true;

                GrdMeter.Rows[0].AllowMerging = true;
                GrdMeter.Rows[1].AllowMerging = true;
                GrdMeter.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdMeter.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //GrdMeter.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                double s = 0, e = 0,X=0;
                int k = 0;
                for (int y = 0; y < Dt1.Rows.Count; y++)
                {
                    GrdMeter.Rows.Count = GrdMeter.Rows.Count + 1;
                    GrdMeter[GrdMeter.Rows.Count - 1, 0] = Dt1.Rows[y]["AllDays"].ToString();
                    GrdMeter[GrdMeter.Rows.Count - 1, 1] = Dt1.Rows[y]["Day"].ToString();
                    k = k + 1;
                    int CRNo = 2;
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        //GrdMeter.Rows.Add();
                        var Results = from Row in Dt.AsEnumerable()
                                      where 
                                     Row.Field<DateTime>("EntryDate") == Convert.ToDateTime(GrdMeter[k + 1, 0].ToString())
                                      select Row;
                        DataTable Found1 = new DataTable();
                        if (Results.Any())
                        {
                            Found1 = Results.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = Found1.Rows[0]["InitialRunningHrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = Found1.Rows[0]["FinalRunningHrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = Found1.Rows[0]["RunningDay"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = Found1.Rows[0]["InitialLoadHrs"].ToString();
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = Found1.Rows[0]["Value"].ToString();
                            //GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 5] = Found1.Rows[0]["LoadDay"].ToString();
                            //CRNo = CRNo + 5;

                        }
                        else
                        {
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 0] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 1] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 2] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 3] = 0.00;
                            GrdMeter[GrdMeter.Rows.Count - 1, CRNo + 4] = 0.00;
                            //CRNo = CRNo + 6;                         
                        }
                        // GrdMeter.Rows.Count = GrdMeter.Rows.Count + (i+1);
                        ////GrdMeter[GrdMeter.Rows.Count - 1, 2] = Dt.Rows[i]["StartTime"].ToString();
                        ////GrdMeter[GrdMeter.Rows.Count - 1, 3] = Dt.Rows[i]["EndTime"].ToString();
                        ////if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 2])))
                        ////{
                        ////    s = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 2]);
                        ////}
                        ////if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 3])))
                        ////{
                        ////    e = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 3]);
                        ////}
                        ////GrdMeter[GrdMeter.Rows.Count - 1, 4] = e - s;
                        ////if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 4])))
                        ////{
                        ////    GrdMeter[GrdMeter.Rows.Count - 1, 5] = Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 4]) * 1000;
                        ////}
                        ////else
                        ////{
                        ////    GrdMeter[GrdMeter.Rows.Count - 1, 5] = 0;
                        ////}
                        ////if (!string.IsNullOrEmpty(Convert.ToString(GrdMeter[GrdMeter.Rows.Count - 1, 5])))
                        ////{
                        ////    X = X + Convert.ToDouble(GrdMeter[GrdMeter.Rows.Count - 1, 5]);
                        ////}
                        ////GrdMeter[GrdMeter.Rows.Count - 1, 6] = X;

                    }
                }
            }
            GrdMeter.Subtotal(AggregateEnum.Clear);
            for (int c = 2; c <= GrdMeter.Cols.Count - 1; c++)
            {

                GrdMeter.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                GrdMeter.SubtotalPosition = SubtotalPositionEnum.BelowData;
            }
            GrdMeter[GrdMeter.Rows.Count - 1, 1] = "TOTAL";

        }
        
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmMeterReadingReport_Load(object sender, EventArgs e)
        {
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s =Convert.ToInt32( SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s-1;
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EntryNo":
                    if (TxtLocationCode.Text != "")
                    {
                        //string str1 = "select distinct EntryNo,EntryDate from Tbl_MeterReading  where  EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        string str1 = "select distinct EntryNo,EntryDate from Tbl_MeterReading  where  1=1";
                        if (TxtLocationCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (cmbtype.Text != "")
                        {
                            str1 = str1 + "and" + " " + "MeterType=" + "'" + cmbtype.Text + "'";
                        }
                        SW.SWComSearch(str1, "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Location Code");
                        TxtLocationCode.Focus();
                        return;
                    }
                    break;
         
                case "ItemCode":
                    if (TxtLocationCode.Text != "")
                    {
                        //string str1 = "select distinct a.ItemCode,b.ItemName from Tbl_MeterReading a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        string str1 = "select distinct a.ItemCode,b.ItemName from Tbl_MeterReading a,Tbl_ItemHd b where a.ItemCode=b.ItemCode";
                        if (TxtLocationCode.Text != " ")
                        {
                            str1 = str1 + " "+ "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (txtentryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "A.EntryNo=" + "'" + txtentryNo.Text + "'";
                        }
                        if (cmbtype.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.MeterType=" + "'" + cmbtype.Text + "'";
                        }
                        SW.SWComSearch(str1, "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Location Code");
                        TxtLocationCode.Focus();
                        return;
                    }
                    break;

                case "Assertcode":
                    if (TxtLocationCode.Text != "")
                    {
                        //string str1 = "select distinct a.ItemCode,b.ItemName from Tbl_MeterReading a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        string str1 = "select distinct a.Itemcode,a.ItemName from Tbl_MaintainMachineHd a,Tbl_MeterReading b where a.Itemcode=b.ItemCode and b.MeterType='" + cmbtype.Text +"'";
                        SW.SWComSearch(str1, "Assertcode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Location Code");
                        TxtLocationCode.Focus();
                        return;
                    }
                    break;
                case "LocationCode":
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "LocationCode", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "EntryNo":
                        txtentryNo.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "Assertcode":
                        txtassertcode.Text = FrmView.listvar;
                        txtassertname.Text = FrmView.ListSubVar;
                        break;
                    case "LocationCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHelp.Visible = false;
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
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lbl2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lbl2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtentryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtentryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lbl3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtentryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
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

        private void txtentryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtentryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lbl3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdMeter.Rows.Count = 1;
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            TxtYear.Text = SW.AccountYear().Substring(0, 4);
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            cmbtype.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdMeter.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbtype.Text == "EB/Diesel" || cmbtype.Text == "Water" )
            {
                label4.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                txtassertcode.Visible = false;
                txtassertname.Visible = false;
                label7.Visible = false;
                label6.Visible = false;
            }
            if (cmbtype.Text == "Compressor")
            {
                label4.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                txtassertcode.Visible = false;
                txtassertname.Visible = false;
                label7.Visible = false;
                label6.Visible = false;
            }
            if (cmbtype.Text == "Consumption")
            {
                label4.Visible = false;
                label6.Visible = true;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                txtassertcode.Visible = true;
                txtassertname.Visible = true;
                label7.Visible = true;

            }

        }

        private void txtassertcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Assertcode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtassertcode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Assertcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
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

        private void txtassertcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Assertcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MeterReadingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtassertcode_Enter(object sender, EventArgs e)
        {
            lbl2.Visible = true;
        }

        private void txtassertcode_Leave(object sender, EventArgs e)
        {
            lbl2.Visible = false;
        }
    }
}
