using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;
using System.IO;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmLeakageReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmLeakageReport()
        {
            InitializeComponent();
        }

        private void FrmLeakageReport_Load(object sender, EventArgs e)
        {
            ShowData("");

        }
        public void ShowData(String WoNo)
        {
            FlxLeakage.AllowMerging = AllowMergingEnum.Free;
            FlxLeakage.Cols = 1;
            FlxLeakage.Rows = 1;
            FlxLeakage.Cols = 10;
            FlxLeakage.Rows = 20;
            FlxLeakage[0, 0] = "";
            FlxLeakage[0, 1] = "";
            FlxLeakage.set_RowHeight(0, 50);
            string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("Untitled") + ".png";
            this.FlxLeakage.SetCellImage(0, 0, Image.FromFile(ImageLocation));
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, FlxLeakage.Cols - 1, "METALLIC BELLOWS (I) PVT. LTD., CHENNAI - 600 115");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlxLeakage.Cols - 1, "LEAKAGE TEST REPORT");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, FlxLeakage.Cols - 1, "");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 0, 3, 3, "DESCRIPTION");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 4, 3, 5, "REPORT NO.");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 6, 3, FlxLeakage.Cols - 1, "DRAWING NO.");


            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 0, 4, 3, "LOOSE FLANGE COMPANSATOR");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 4, 4, 5, "MB/LT/2165/01");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 6, 4, FlxLeakage.Cols - 1, "2GZ 468 28213 VER 001");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 0, 5, 3, "SERIAL NO");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 4, 5, 5, "INSPECTION DATE");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 6, 5, FlxLeakage.Cols - 1, "TEST REQUIRMENT");



            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 0, 6, 3, "MB/EXP");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 4, 6, 5, "20/01/2019");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 6, 6, FlxLeakage.Cols - 1, "L40/52");

            FlxLeakage[7, 0] = "ITEM NO.";

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 1, 7, 3, "PRESSURE TEST PARAMETERS");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 4, 7, 5, "REQUIRMENT");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 6, 7, FlxLeakage.Cols - 1, "OBSERVATIONS");



            //
            FlxLeakage[8, 0] = "1";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 1, 8, 3, "Medium");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 4, 8, 5, "Helium");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 6, 8, FlxLeakage.Cols - 1, "Helium");

            FlxLeakage[9, 0] = "2";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 1, 9, 3, "Design Pressure");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 4, 9, 5, "4.3 bar");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 6, 9, FlxLeakage.Cols - 1, "4.3 bar");

            FlxLeakage[10, 0] = "3";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 1, 10, 3, "Test Pressure");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 4, 10, 5, "4.3 bar");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 6, 10, FlxLeakage.Cols - 1, "4.3 bar");

            FlxLeakage[11, 0] = "4";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 1, 11, 3, "Range of Pressure gauge");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 4, 11, 5, "-");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 6, 11, FlxLeakage.Cols - 1, "0-16 Kg/cm²(g)");

            FlxLeakage[12, 0] = "5";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 1, 12, 3, "Calibration date of Pressure gauge");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 4, 12, 5, "-");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 6, 12, FlxLeakage.Cols - 1, "");

            FlxLeakage[13, 0] = "6";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 1, 13, 3, "Due date of pressure gauge");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 4, 13, 5, "-");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 6, 13, FlxLeakage.Cols - 1, "");

            FlxLeakage[14, 0] = "7";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 1, 14, 3, "Pressure Gauge Number");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 4, 14, 5, "-");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 6, 14, FlxLeakage.Cols - 1, "MB/06");

            FlxLeakage[15, 0] = "8";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 1, 15, 3, "Calibration Agency");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 4, 15, 5, "-");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 6, 15, FlxLeakage.Cols - 1, "MACRO CALIBRATION SERVICE");

            FlxLeakage[16, 0] = "9";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 1, 16, 3, "Time");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 4, 16, 5, "Min. 3mins");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 6, 16, FlxLeakage.Cols - 1, "3mins");

            FlxLeakage[17, 0] = "10";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 17, 1, 17, 3, "Leakage Rate");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 17, 4, 17, FlxLeakage.Cols - 1, "8.28 X 10ˉ⁶mbar l s-1");

            FlxLeakage[18, 0] = "11";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 18, 1, 18, 3, "Name of Examiner");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 18, 4, 18, FlxLeakage.Cols - 1, "");

            FlxLeakage[19, 0] = "12";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 19, 1, 19, 3, "Examiner Stamping on Vessel");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 19, 4, 19, FlxLeakage.Cols - 1, "");


            ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("1") + ".png";
            for (int i = 4; i < FlxLeakage.Cols; i++)
            {
                this.FlxLeakage.SetCellImage(19, i, Image.FromFile(ImageLocation));
            }
          
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

            DataSet Dtnew = new DataSet();
            Dtnew = BL.SelectLeakageTest(WoNo, "Detailed");
            if (Dtnew.Tables[0].Rows.Count > 0)
            {
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 4, 15, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["Gaugedate"]));
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 4, 16, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["DueDate"]));
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 18, 4, 18, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["userid"]));
            }

            DataSet Dt = new DataSet();
            Dt = BL.SelectLeakageTest(WoNo, "BtnProcess");
            if (Dt.Tables[0].Rows.Count > 0)
            {

                if (Dt.Tables[1].Rows.Count > 0)
                {

                    /*Fill Parameter Details*/
                    int j = 1;
                    int R = 1;

                    /*Fill Charcter*/
                    int Row_Ref = 0;

                            //for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                //{
                Loop:


                    //if (k >= Dt.Tables[1].Rows.Count)
                    //{
                    //    FlxLeakage.Rows += 1;
                    //    Row_Ref = FlxLeakage.Rows - 1;
                    //    FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                    //    j = 1;
                    //    k = 0;
                    //}
                    if (j == FlxLeakage.Cols)
                    {
                        //FlxLeakage.Rows += 1;
                        //Row_Ref = FlxLeakage.Rows - 1;
                        //FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                        //j = 1;
                        for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                        {
                            FlxLeakage.Rows += 1;
                            FlxLeakage[FlxLeakage.Rows - 1, 0] = "Result (" + Dt.Tables[1].Rows[k][0].ToString() + ")";

                            if (Dt.Tables[2].Rows.Count > 0)
                            {
                                for (int c = 0; c < FlxLeakage.Cols; c++)
                                {
                                    var Results = from row in Dt.Tables[2].AsEnumerable()
                                                  where ((row.Field<string>("COLUMN_NAME") == Convert.ToString(FlxLeakage[Row_Ref, c])) && (row.Field<string>("Character") == Convert.ToString(Dt.Tables[1].Rows[k][0])))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    if (Found.Rows.Count > 0)
                                    {
                                        FlxLeakage[FlxLeakage.Rows - 1, c] = Convert.ToString(Found.Rows[0]["Value"]);
                                    }
                                }
                            }
                        }

                        j = 1;

                    }
                    FlxLeakage.Rows += 1;
                    FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                    for (int i = R; i < Dt.Tables[0].Rows.Count; i++)
                    {


                        if (j == FlxLeakage.Cols)
                        {
                            goto Loop;
                        }
                        Row_Ref = FlxLeakage.Rows - 1;
                        FlxLeakage[FlxLeakage.Rows - 1, j] = Convert.ToString(Dt.Tables[0].Rows[i - 1]["COLUMN_NAME"]);



                        j++;
                        R++;

                    }
                    if (R == Dt.Tables[0].Rows.Count)
                    {
                        for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                        {
                            FlxLeakage.Rows += 1;
                            FlxLeakage[FlxLeakage.Rows - 1, 0] = "Result (" + Dt.Tables[1].Rows[k][0].ToString() + ")";

                            if (Dt.Tables[2].Rows.Count > 0)
                            {
                                for (int c = 0; c < FlxLeakage.Cols; c++)
                                {
                                    var Results = from row in Dt.Tables[2].AsEnumerable()
                                                  where ((row.Field<string>("COLUMN_NAME") == Convert.ToString(FlxLeakage[Row_Ref, c])) && (row.Field<string>("Character") == Convert.ToString(Dt.Tables[1].Rows[k][0])))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    if (Found.Rows.Count > 0)
                                    {
                                        FlxLeakage[FlxLeakage.Rows - 1, c] = Convert.ToString(Found.Rows[0]["Value"]);
                                    }
                                }
                            }
                        }
                    }
                    //}
                }
                else
                {
                    MessageBox.Show("Not Found Characterstic", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            FlxLeakage.AllowMerging = AllowMergingEnum.Free;
            for (int k = 0; k < FlxLeakage.Rows; k++)
            {
                if (k <= 19)
                {
                    FlxLeakage.set_MergeRow(k, true);
                }
            }
            CellRange rg = FlxLeakage.GetCellRange(0, 0, FlxLeakage.Rows - 1, FlxLeakage.Cols - 1);
            rg.StyleNew.Border.Color = Color.Black;
            CellRange rg2 = FlxLeakage.GetCellRange(0, 0, FlxLeakage.Rows - 1, FlxLeakage.Cols - 1);
            rg2.StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //rg.StyleNew.BackColor = Color.Black;
            FlxLeakage.AutoSizeCols();
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 0, FlxLeakage.Cols - 1, true);

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 0, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 4, 3, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 6, 3, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 0, 5, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 4, 5, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 6, 5, FlxLeakage.Cols - 1, true);

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 0, 7, 0, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 1, 7, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 4, 7, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 6, 7, FlxLeakage.Cols - 1, true);



            PrintDocument pd = FlxLeakage.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = false;

            //System.Drawing.Printing.Margins m = pd.DefaultPageSettings.Margins;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 100;
            m.Right = 100;
            m.Top = 25;
            m.Bottom = 25;
            FlxLeakage.PrintGrid("Leakage", PrintGridFlags.ShowPrintDialog | PrintGridFlags.FitToPageWidth);

            //PrintDocument pd = FlxLeakage.PrintParameters.PrintDocument;
            //pd.DefaultPageSettings.Landscape = true;
            //Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            //FlxLeakage.PrintGrid("Inventory",
            //    PrintGridFlags.ShowPreviewDialog |
            //    PrintGridFlags.FitToPageWidth);


        }
        public void ShowData1(String WoNo)
        {
            FlxLeakage.AllowMerging = AllowMergingEnum.Free;
            FlxLeakage.Cols = 1;
            FlxLeakage.Rows = 1;
            FlxLeakage.Cols = 10;
            FlxLeakage.Rows = 20;
            FlxLeakage[0, 0] = "";
            FlxLeakage[0, 1] = "";
            FlxLeakage.set_RowHeight(0, 50);
            string ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("Untitled") + ".png";
            this.FlxLeakage.SetCellImage(0, 0, Image.FromFile(ImageLocation));
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
            this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, FlxLeakage.Cols - 1, "METALLIC BELLOWS (I) PVT. LTD., CHENNAI - 600 115");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlxLeakage.Cols - 1, "PRESSURE TEST REPORT");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, FlxLeakage.Cols - 1, "");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 0, 3, 3, "DESCRIPTION");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 4, 3, 5, "REPORT NO.");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 6, 3, FlxLeakage.Cols - 1, "DRAWING NO.");


            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 0, 4, 3, "LOOSE FLANGE COMPANSATOR");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 4, 4, 5, "MB/PT/2165/01");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 4, 6, 4, FlxLeakage.Cols - 1, "2GZ 468 28213 VER 001");

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 0, 5, 3, "SERIAL NO");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 4, 5, 5, "INSPECTION DATE");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 5, 6, 5, FlxLeakage.Cols - 1, "TEST REQUIRMENT");



            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 0, 6, 3, "MB/EXP");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 4, 6, 5, "20/01/2019");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 6, 6, 6, FlxLeakage.Cols - 1, "L40/52");

            FlxLeakage[7, 0] = "ITEM NO.";

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 1, 7, 3, "PRESSURE TEST PARAMETERS");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 4, 7, 5, "REQUIRMENT");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 7, 6, 7, FlxLeakage.Cols - 1, "OBSERVATIONS");



            //
            FlxLeakage[8, 0] = "1";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 1, 8, 3, "Medium");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 4, 8, 5, "Water");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 8, 6, 8, FlxLeakage.Cols - 1, "Water");

            FlxLeakage[9, 0] = "2";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 1, 9, 3, "Design Pressure");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 4, 9, 5, "7.5 bar");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 9, 6, 9, FlxLeakage.Cols - 1, "7.5 bar");

            FlxLeakage[10, 0] = "3";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 1, 10, 3, "Test Pressure");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 4, 10, 5, "11.5 bar");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 10, 6, 10, FlxLeakage.Cols - 1, "11.5 bar");

            FlxLeakage[11, 0] = "4";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 1, 11, 3, "Time");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 4, 11, 5, "1 minutes");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 11, 6, 11, FlxLeakage.Cols - 1, "1 minutes");

            FlxLeakage[12, 0] = "5";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 1, 12, 3, "PRESSURE TEST PARAMETERS");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 4, 12, FlxLeakage.Cols - 1, "-");
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 12, 6, 12, FlxLeakage.Cols - 1, "21/07/2018");

            FlxLeakage[13, 0] = "5.1";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 1, 13, 3, "Pressure Gauge Make");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 4, 13, FlxLeakage.Cols - 1, "WAAREE");
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 13, 6, 13, FlxLeakage.Cols - 1, "09/07/2018");

            FlxLeakage[14, 0] = "5.2";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 1, 14, 3, "Pressure Gauge Range");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 4, 14, FlxLeakage.Cols - 1, "0-21 Kg/cm²");
           // FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 14, 6, 14, FlxLeakage.Cols - 1, "MB/06");

            FlxLeakage[15, 0] = "5.3";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 1, 15, 3, "Calibration date of pressure gauge");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 4, 15, FlxLeakage.Cols - 1, "");
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 6, 15, FlxLeakage.Cols - 1, "MACRO CALIBRATION SERVICE");

            FlxLeakage[16, 0] = "5.4";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 1, 16, 3, "Due date of Pressure gauge");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 4, 16, FlxLeakage.Cols - 1, "");
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 6, 16, FlxLeakage.Cols - 1, "3mins");

            FlxLeakage[17, 0] = "5.5";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 17, 1, 17, 3, "Pressure gauge number");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 17, 4, 17, FlxLeakage.Cols - 1, "MB/06-A");

            FlxLeakage[18, 0] = "5.6";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 18, 1, 18, 3, "Calibration Agency");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 18, 4, 18, FlxLeakage.Cols - 1, "MACRO CALIBRATION SERVICE");

            FlxLeakage[19, 0] = "6";
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 19, 1, 19, 3, "Name Of Examiner");
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 19, 4, 19, FlxLeakage.Cols - 1, "");


            //ImageLocation = Path.GetDirectoryName(Application.ExecutablePath) + "\\Skill\\" + Convert.ToString("1") + ".png";
            //for (int i = 4; i < FlxLeakage.Cols; i++)
            //{
            //    this.FlxLeakage.SetCellImage(19, i, Image.FromFile(ImageLocation));
            //}

            //this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.CenterTop;
            //this.FlxLeakage.Styles.Normal.ImageAlign = C1.Win.C1FlexGrid.ImageAlignEnum.Stretch;



            DataSet Dtnew = new DataSet();
            Dtnew = BL.SelectLeakageTest(WoNo, "Detailed");
            if (Dtnew.Tables[0].Rows.Count > 0)
            {
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 15, 4, 15, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["Gaugedate"]));
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 16, 4, 16, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["DueDate"]));
                FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 19, 4, 19, FlxLeakage.Cols - 1, Convert.ToString(Dtnew.Tables[0].Rows[0]["userid"]));
            }

            DataSet Dt = new DataSet();
            Dt = BL.SelectLeakageTest(WoNo, "BtnProcess");
            if (Dt.Tables[0].Rows.Count > 0)
            {

                if (Dt.Tables[1].Rows.Count > 0)
                {

                    /*Fill Parameter Details*/
                    int j = 1;
                    int R = 1;

                    /*Fill Charcter*/
                    int Row_Ref = 0;

                            //for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                //{
                Loop:


                    //if (k >= Dt.Tables[1].Rows.Count)
                    //{
                    //    FlxLeakage.Rows += 1;
                    //    Row_Ref = FlxLeakage.Rows - 1;
                    //    FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                    //    j = 1;
                    //    k = 0;
                    //}
                    if (j == FlxLeakage.Cols)
                    {
                        //FlxLeakage.Rows += 1;
                        //Row_Ref = FlxLeakage.Rows - 1;
                        //FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                        //j = 1;
                        for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                        {
                            FlxLeakage.Rows += 1;
                            FlxLeakage[FlxLeakage.Rows - 1, 0] = "Result (" + Dt.Tables[1].Rows[k][0].ToString() + ")";

                            if (Dt.Tables[2].Rows.Count > 0)
                            {
                                for (int c = 0; c < FlxLeakage.Cols; c++)
                                {
                                    var Results = from row in Dt.Tables[2].AsEnumerable()
                                                  where ((row.Field<string>("COLUMN_NAME") == Convert.ToString(FlxLeakage[Row_Ref, c])) && (row.Field<string>("Character") == Convert.ToString(Dt.Tables[1].Rows[k][0])))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    if (Found.Rows.Count > 0)
                                    {
                                        FlxLeakage[FlxLeakage.Rows - 1, c] = Convert.ToString(Found.Rows[0]["Value"]);
                                    }
                                }
                            }
                        }

                        j = 1;
                    }
                    FlxLeakage.Rows += 1;
                    FlxLeakage[FlxLeakage.Rows - 1, 0] = "Serial No";
                    for (int i = R; i < Dt.Tables[0].Rows.Count; i++)
                    {
                        if (j == FlxLeakage.Cols)
                        {
                            goto Loop;
                        }
                        Row_Ref = FlxLeakage.Rows - 1;
                        FlxLeakage[FlxLeakage.Rows - 1, j] = Convert.ToString(Dt.Tables[0].Rows[i - 1]["COLUMN_NAME"]);
                        j++;
                        R++;

                    }
                    if (R == Dt.Tables[0].Rows.Count)
                    {
                        for (int k = 0; k < Dt.Tables[1].Rows.Count; k++)
                        {
                            FlxLeakage.Rows += 1;
                            FlxLeakage[FlxLeakage.Rows - 1, 0] = "Result (" + Dt.Tables[1].Rows[k][0].ToString() + ")";

                            if (Dt.Tables[2].Rows.Count > 0)
                            {
                                for (int c = 0; c < FlxLeakage.Cols; c++)
                                {
                                    var Results = from row in Dt.Tables[2].AsEnumerable()
                                                  where ((row.Field<string>("COLUMN_NAME") == Convert.ToString(FlxLeakage[Row_Ref, c])) && (row.Field<string>("Character") == Convert.ToString(Dt.Tables[1].Rows[k][0])))
                                                  select row;
                                    DataTable Found = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found = Results.CopyToDataTable();
                                    }
                                    if (Found.Rows.Count > 0)
                                    {
                                        FlxLeakage[FlxLeakage.Rows - 1, c] = Convert.ToString(Found.Rows[0]["Value"]);
                                    }
                                }
                            }
                        }
                    }
                    //}
                }
                else
                {
                    MessageBox.Show("Not Found Characterstic", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            FlxLeakage.AllowMerging = AllowMergingEnum.Free;
            for (int k = 0; k < FlxLeakage.Rows; k++)
            {
                if (k <= 19)
                {
                    FlxLeakage.set_MergeRow(k, true);
                }
            }
            CellRange rg = FlxLeakage.GetCellRange(0, 0, FlxLeakage.Rows - 1, FlxLeakage.Cols - 1);
            rg.StyleNew.Border.Color = Color.Black;
            CellRange rg2 = FlxLeakage.GetCellRange(0, 0, FlxLeakage.Rows - 1, FlxLeakage.Cols - 1);
            rg2.StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //rg.StyleNew.BackColor = Color.Black;
            FlxLeakage.AutoSizeCols();
            //FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 0, FlxLeakage.Cols - 1, true);

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 1, 0, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 4, 3, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 6, 3, FlxLeakage.Cols - 1, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 0, 5, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 4, 5, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 5, 6, 5, FlxLeakage.Cols - 1, true);

            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 0, 7, 0, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 1, 7, 3, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 4, 7, 5, true);
            FlxLeakage.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 7, 6, 7, FlxLeakage.Cols - 1, true);



            PrintDocument pd = FlxLeakage.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = false;

            //System.Drawing.Printing.Margins m = pd.DefaultPageSettings.Margins;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 100;
            m.Right = 100;
            m.Top = 25;
            m.Bottom = 25;
            FlxLeakage.PrintGrid("Leakage", PrintGridFlags.ShowPrintDialog | PrintGridFlags.FitToPageWidth);

            //PrintDocument pd = FlxLeakage.PrintParameters.PrintDocument;
            //pd.DefaultPageSettings.Landscape = true;
            //Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            //FlxLeakage.PrintGrid("Inventory",
            //    PrintGridFlags.ShowPreviewDialog |
            //    PrintGridFlags.FitToPageWidth);


        }
    }
}
