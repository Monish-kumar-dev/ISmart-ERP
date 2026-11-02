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
    public partial class FrmCostEstimationNew : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        String ErrorResult, TmpInc, Incno;

        public FrmCostEstimationNew()
        {
            InitializeComponent();
        }

        private void FrmCostEstimationNew_Load(object sender, EventArgs e)
        {

     
            GrdFill();
            GrdFill1();
            GrdFill2();
            GrdFill3();
            GrdFill4();
            GrdFill5();
            GrdFill6();
            GrdFill7();
            
            
        }

        private void GrdFill()
        {
            FlexPackingSlipNew.Clear();
            FlexPackingSlipNew.Rows.Count = 3;
            FlexPackingSlipNew.Cols.Count = 10;
            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.RestrictCols;
            FlexPackingSlipNew.AllowDragging = AllowDraggingEnum.Both;
            FlexPackingSlipNew.AllowFreezing = AllowFreezingEnum.Both;
            FlexPackingSlipNew.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
          //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            FlexPackingSlipNew[0, 0] = "SL NO";
            FlexPackingSlipNew[1, 0] = "SL NO";
            //FlexPackingSlipNew[0, 1] = "Package No";
            //FlexPackingSlipNew[1, 1] = "Package No";
            //FlexPackingSlipNew[0, 2] = "Item Details";
            //FlexPackingSlipNew[1, 2] = "Item Details";
            FlexPackingSlipNew[0, 1] = "MATERIAL COST";
            FlexPackingSlipNew[0, 2] = "MATERIAL COST";
            FlexPackingSlipNew[0, 3] = "MATERIAL COST";
            FlexPackingSlipNew[0, 4] = "MATERIAL COST";
            FlexPackingSlipNew[0, 5] = "MATERIAL COST";
            FlexPackingSlipNew[0, 6] = "MATERIAL COST";
            FlexPackingSlipNew[0, 7] = "MATERIAL COST";
            FlexPackingSlipNew[0, 8] = "MATERIAL COST";
            FlexPackingSlipNew[0, 9] = "MATERIAL COST";
            FlexPackingSlipNew[1, 1] = "MATERIAL DESCRIPTION";
            FlexPackingSlipNew[1, 2] = "QTY/PART(NOS)";
            FlexPackingSlipNew[1, 3] = "GROSS MATERIAL WEIGHT (KG)";
            FlexPackingSlipNew[1, 4] = "NET MATERIAL WEIGHT (KG)";
            FlexPackingSlipNew[1, 5] = "MATERIAL COST/KG";
            FlexPackingSlipNew[1, 6] = "SCRAP RATE/KG";
            FlexPackingSlipNew[1, 7] = "GROSS  MATL. COST";
            FlexPackingSlipNew[1, 8] = "SCRAP REVENUE/PART";
            FlexPackingSlipNew[1, 9] = "TOTAL MATERIAL COST";


            FlexPackingSlipNew.Rows[0].AllowMerging = true;
            FlexPackingSlipNew.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Rows[1].AllowMerging = true;
            FlexPackingSlipNew.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[0].AllowMerging = true;
            FlexPackingSlipNew.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[1].AllowMerging = true;
            FlexPackingSlipNew.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[2].AllowMerging = true;
            FlexPackingSlipNew.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[3].AllowMerging = true;
            FlexPackingSlipNew.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[4].AllowMerging = true;
            FlexPackingSlipNew.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[5].AllowMerging = true;
            FlexPackingSlipNew.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[6].AllowMerging = true;
            FlexPackingSlipNew.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[7].AllowMerging = true;
            FlexPackingSlipNew.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[8].AllowMerging = true;
            FlexPackingSlipNew.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[9].AllowMerging = true;
            FlexPackingSlipNew.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexPackingSlipNew.Cols[10].AllowMerging = true;
            //FlexPackingSlipNew.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexPackingSlipNew.Cols[11].AllowMerging = true;
            //FlexPackingSlipNew.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexPackingSlipNew.Cols[12].AllowMerging = true;
            //FlexPackingSlipNew.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            //FlexPackingSlipNew.AutoSizeCols();
            FlexPackingSlipNew.Cols[0].Width = 50;
            FlexPackingSlipNew.Cols[1].Width = 175;
            FlexPackingSlipNew.Cols[2].Width = 175;
            FlexPackingSlipNew.Cols[3].Width = 175;
            FlexPackingSlipNew.Cols[4].Width = 175;
            FlexPackingSlipNew.Cols[5].Width = 175;
            FlexPackingSlipNew.Cols[6].Width = 175;
            FlexPackingSlipNew.Cols[7].Width = 175;
            FlexPackingSlipNew.Cols[8].Width = 175;
            FlexPackingSlipNew.Cols[9].Width = 175;


          


        }


        private void GrdFill3()
        {
            c1FlexGrid3.Clear();
            c1FlexGrid3.Rows.Count = 3;
            c1FlexGrid3.Cols.Count = 3;
            c1FlexGrid3.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid3.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid3.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid3.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid3.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid3[0, 0] = "SL NO";
            c1FlexGrid3[1, 0] = "SL NO";

            c1FlexGrid3[0, 1] = "TOTAL COST BREAKDOWN";
            c1FlexGrid3[0, 2] = "TOTAL COST BREAKDOWN";
            c1FlexGrid3[1, 1] = "Description";
            c1FlexGrid3[1, 2] = "Rate";
        
            c1FlexGrid3.Rows[0].AllowMerging = true;
            c1FlexGrid3.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid3.Rows[1].AllowMerging = true;
            c1FlexGrid3.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid3.Cols[0].AllowMerging = true;
            c1FlexGrid3.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid3.Cols[1].AllowMerging = true;
            c1FlexGrid3.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid3.Cols[2].AllowMerging = true;
            c1FlexGrid3.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid3.Cols[0].Width = 50;
            c1FlexGrid3.Cols[1].Width = 175;
            c1FlexGrid3.Cols[2].Width = 175;
        }

        private void GrdFill4()
        {
            c1FlexGrid4.Clear();
            c1FlexGrid4.Rows.Count = 3;
            c1FlexGrid4.Cols.Count = 3;
            c1FlexGrid4.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid4.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid4.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid4.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid4.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid4[0, 0] = "SL NO";
            c1FlexGrid4[1, 0] = "SL NO";

            c1FlexGrid4[0, 1] = "PACKING COST";
            c1FlexGrid4[0, 2] = "PACKING COST";
            c1FlexGrid4[1, 1] = "Description";
            c1FlexGrid4[1, 2] = "Rate";
            c1FlexGrid4.Rows[0].AllowMerging = true;
            c1FlexGrid4.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid4.Rows[1].AllowMerging = true;
            c1FlexGrid4.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid4.Cols[0].AllowMerging = true;
            c1FlexGrid4.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid4.Cols[1].AllowMerging = true;
            c1FlexGrid4.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid4.Cols[2].AllowMerging = true;
            c1FlexGrid4.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid4.Cols[0].Width = 50;
            c1FlexGrid4.Cols[1].Width = 175;
            c1FlexGrid4.Cols[2].Width = 175;
        }

        //private void GrdFill5()
        //{
        //    c1FlexGrid5.Clear();
        //    c1FlexGrid5.Rows.Count = 3;
        //    c1FlexGrid5.Cols.Count = 3;
        //    c1FlexGrid5.AllowMerging = AllowMergingEnum.RestrictCols;
        //    c1FlexGrid5.AllowDragging = AllowDraggingEnum.Both;
        //    c1FlexGrid5.AllowFreezing = AllowFreezingEnum.Both;
        //    c1FlexGrid5.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
        //    c1FlexGrid5.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
        //    //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

        //    c1FlexGrid5[0, 0] = "SL NO";
        //    c1FlexGrid5[1, 0] = "SL NO";

        //    c1FlexGrid5[0, 1] = "LOGISTICS COST";
        //    c1FlexGrid5[0, 2] = "LOGISTICS COST";
        //    c1FlexGrid5[1, 1] = "Description";
        //    c1FlexGrid5[1, 2] = "Rate";
        //    c1FlexGrid5.Rows[0].AllowMerging = true;
        //    c1FlexGrid5.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    c1FlexGrid5.Rows[1].AllowMerging = true;
        //    c1FlexGrid5.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    c1FlexGrid5.Cols[0].AllowMerging = true;
        //    c1FlexGrid5.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    c1FlexGrid5.Cols[1].AllowMerging = true;
        //    c1FlexGrid5.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    c1FlexGrid5.Cols[2].AllowMerging = true;
        //    c1FlexGrid5.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        //    c1FlexGrid5.Cols[0].Width = 50;
        //    c1FlexGrid5.Cols[1].Width = 175;
        //    c1FlexGrid5.Cols[2].Width = 175;
        //}

        private void GrdFill5()
        {
            c1FlexGrid8.Clear();
            c1FlexGrid8.Rows.Count = 3;
            c1FlexGrid8.Cols.Count = 3;
            c1FlexGrid8.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid8.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid8.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid8.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid8.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid8[0, 0] = "SL NO";
            c1FlexGrid8[1, 0] = "SL NO";

            c1FlexGrid8[0, 1] = "LOGISTICS COST";
            c1FlexGrid8[0, 2] = "LOGISTICS COST";
            c1FlexGrid8[1, 1] = "Description";
            c1FlexGrid8[1, 2] = "Rate";
            c1FlexGrid8.Rows[0].AllowMerging = true;
            c1FlexGrid8.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid8.Rows[1].AllowMerging = true;
            c1FlexGrid8.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid8.Cols[0].AllowMerging = true;
            c1FlexGrid8.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid8.Cols[1].AllowMerging = true;
            c1FlexGrid8.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid8.Cols[2].AllowMerging = true;
            c1FlexGrid8.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid8.Cols[0].Width = 50;
            c1FlexGrid8.Cols[1].Width = 175;
            c1FlexGrid8.Cols[2].Width = 175;
        }

        private void GrdFill6()
        {
            c1FlexGrid6.Clear();
            c1FlexGrid6.Rows.Count = 3;
            c1FlexGrid6.Cols.Count = 3;
            c1FlexGrid6.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid6.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid6.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid6.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid6.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid6[0, 0] = "SL NO";
            c1FlexGrid6[1, 0] = "SL NO";

            c1FlexGrid6[0, 1] = "TOOLING AMMORTIZATION COST";
            c1FlexGrid6[0, 2] = "TOOLING AMMORTIZATION COST";
            c1FlexGrid6[1, 1] = "Description";
            c1FlexGrid6[1, 2] = "Rate";
            c1FlexGrid6.Rows[0].AllowMerging = true;
            c1FlexGrid6.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid6.Rows[1].AllowMerging = true;
            c1FlexGrid6.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid6.Cols[0].AllowMerging = true;
            c1FlexGrid6.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid6.Cols[1].AllowMerging = true;
            c1FlexGrid6.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid6.Cols[2].AllowMerging = true;
            c1FlexGrid6.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid6.Cols[0].Width = 50;
            c1FlexGrid6.Cols[1].Width = 175;
            c1FlexGrid6.Cols[2].Width = 175;
        }

        private void GrdFill7()
        {
            c1FlexGrid7.Clear();
            c1FlexGrid7.Rows.Count = 3;
            c1FlexGrid7.Cols.Count = 3;
            c1FlexGrid7.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid7.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid7.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid7.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid7.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid7[0, 0] = "SL NO";
            c1FlexGrid7[1, 0] = "SL NO";

            c1FlexGrid7[0, 1] = "SGA & PROFIT";
            c1FlexGrid7[0, 2] = "SGA & PROFIT";
            c1FlexGrid7[1, 1] = "Description";
            c1FlexGrid7[1, 2] = "Rate";
            c1FlexGrid7.Rows[0].AllowMerging = true;
            c1FlexGrid7.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid7.Rows[1].AllowMerging = true;
            c1FlexGrid7.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid7.Cols[0].AllowMerging = true;
            c1FlexGrid7.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid7.Cols[1].AllowMerging = true;
            c1FlexGrid7.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid7.Cols[2].AllowMerging = true;
            c1FlexGrid7.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid7.Cols[0].Width = 50;
            c1FlexGrid7.Cols[1].Width = 175;
            c1FlexGrid7.Cols[2].Width = 175;
        }

        private void GrdFill2()
        {
            c1FlexGrid2.Clear();
            c1FlexGrid2.Rows.Count = 4;
            c1FlexGrid2.Cols.Count = 16;
            c1FlexGrid2.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid2.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid2.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid2.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid2[0, 0] = "SL NO";
            c1FlexGrid2[1, 0] = "SL NO";
            c1FlexGrid2[0, 1] = "CONVERSION COST";
            c1FlexGrid2[0, 2] = "CONVERSION COST";
            c1FlexGrid2[0, 3] = "CONVERSION COST";
            c1FlexGrid2[0, 4] = "CONVERSION COST";
            c1FlexGrid2[0, 5] = "CONVERSION COST";
            c1FlexGrid2[0, 6] = "CONVERSION COST";
            c1FlexGrid2[0, 7] = "CONVERSION COST";
            c1FlexGrid2[0, 8] = "CONVERSION COST";
            c1FlexGrid2[0, 9] = "CONVERSION COST";
            c1FlexGrid2[0, 10] = "CONVERSION COST";
            c1FlexGrid2[0, 11] = "CONVERSION COST";
            c1FlexGrid2[0, 12] = "CONVERSION COST";

            c1FlexGrid2[1, 1] = "PROCESS DESCRIPTION";
            c1FlexGrid2[1, 2] = "PROCESS DESCRIPTION";
            c1FlexGrid2[1, 3] = "PROCESS DESCRIPTION";

            c1FlexGrid2[2, 1] = "OPERATION NAME";
            c1FlexGrid2[2, 2] = "EQUIPMENT NAME";
            c1FlexGrid2[2, 3] = "EQUIPMENT SPECIFICATION";
 

            c1FlexGrid2[1, 4] = "PROCESSING TIME";
            c1FlexGrid2[1, 5] = "PROCESSING TIME";
        

            c1FlexGrid2[2, 4] = "CYCLE TIME (SEC)";
     
            c1FlexGrid2[2, 5] = "PIECES PER CYCLE / CAVITY";


            c1FlexGrid2[1, 6] = "LABOUR COST";
            c1FlexGrid2[1, 7] = "LABOUR COST";
            c1FlexGrid2[1, 8] = "LABOUR COST";


            c1FlexGrid2[2, 6] = "NO. OF LABOURS";
            c1FlexGrid2[2, 7] = "RATE/HOUR";
            c1FlexGrid2[2, 8] = "COST/PART";



            c1FlexGrid2[1, 9] = "BURDEN COST";
            c1FlexGrid2[1, 10] = "BURDEN COST";


            c1FlexGrid2[2, 9] = "RATE/HOUR";
            c1FlexGrid2[2, 10] = "COST/PART";

            c1FlexGrid2[1, 11] = "SETUP COST";
            c1FlexGrid2[1, 12] = "SETUP COST";
            c1FlexGrid2[1, 13] = "SETUP COST";



            c1FlexGrid2[2, 11] = "SETUP TIME (Min)";
            c1FlexGrid2[2, 12] = "LOT RUN SIZE";

            c1FlexGrid2[2, 13] = "COST/PART";



            c1FlexGrid2[0, 14] = "TOTAL PROCESS COST";
            c1FlexGrid2[2, 14] = "TOTAL PROCESS COST";


            c1FlexGrid2[0, 15] = "Remarks";
            c1FlexGrid2[2, 15] = "Remarks";


            c1FlexGrid2.Rows[0].AllowMerging = true;
            c1FlexGrid2.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Rows[1].AllowMerging = true;
            c1FlexGrid2.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[0].AllowMerging = true;
            c1FlexGrid2.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[1].AllowMerging = true;
            c1FlexGrid2.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[2].AllowMerging = true;
            c1FlexGrid2.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[3].AllowMerging = true;
            c1FlexGrid2.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[4].AllowMerging = true;
            c1FlexGrid2.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[5].AllowMerging = true;
            c1FlexGrid2.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[6].AllowMerging = true;
            c1FlexGrid2.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[7].AllowMerging = true;
            c1FlexGrid2.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[8].AllowMerging = true;
            c1FlexGrid2.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[9].AllowMerging = true;
            c1FlexGrid2.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[10].AllowMerging = true;
            c1FlexGrid2.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[11].AllowMerging = true;
            c1FlexGrid2.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.Cols[12].AllowMerging = true;
            c1FlexGrid2.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid2.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            //FlexPackingSlipNew.AutoSizeCols();
            c1FlexGrid2.Cols[0].Width = 50;
            c1FlexGrid2.Cols[1].Width = 175;
            c1FlexGrid2.Cols[2].Width = 175;
            c1FlexGrid2.Cols[3].Width = 175;
            c1FlexGrid2.Cols[4].Width = 175;
            c1FlexGrid2.Cols[5].Width = 175;
            c1FlexGrid2.Cols[6].Width = 175;
            c1FlexGrid2.Cols[7].Width = 175;
            c1FlexGrid2.Cols[8].Width = 175;
            c1FlexGrid2.Cols[9].Width = 175;

            c1FlexGrid2.Cols[10].Width = 175;
            c1FlexGrid2.Cols[11].Width = 175;
            c1FlexGrid2.Cols[12].Width = 175;
            c1FlexGrid2.Cols[13].Width = 175;
            c1FlexGrid2.Cols[14].Width = 175;
            c1FlexGrid2.Cols[15].Width = 175;



        }


        private void GrdFill1()
        {
            c1FlexGrid1.Clear();
            c1FlexGrid1.Rows.Count = 3;
            c1FlexGrid1.Cols.Count = 9;
            c1FlexGrid1.AllowMerging = AllowMergingEnum.RestrictCols;
            c1FlexGrid1.AllowDragging = AllowDraggingEnum.Both;
            c1FlexGrid1.AllowFreezing = AllowFreezingEnum.Both;
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            //  FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid1[0, 0] = "SL NO";
            c1FlexGrid1[1, 0] = "SL NO";
            c1FlexGrid1[0, 1] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 2] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 3] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 4] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 5] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 6] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 7] = "PURCHASE / SECONDARY PROCESS COST";
            c1FlexGrid1[0, 8] = "PURCHASE / SECONDARY PROCESS COST";

            c1FlexGrid1[1, 1] = "PART NUMBER";
            c1FlexGrid1[1, 2] = "PART (or) PROCESS DESCRIPTION";
            c1FlexGrid1[1, 3] = "SUPPLIER NAME";
            c1FlexGrid1[1, 4] = "SUPPLIER COUNTRY";
            c1FlexGrid1[1, 5] = "Fin Wt";
            c1FlexGrid1[1, 6] = "UNIT OF MEASRUE (UoM)";
            c1FlexGrid1[1, 7] = "COST/Kg";
            c1FlexGrid1[1, 8] = "TOTAL MATERIAL COST";



            c1FlexGrid1.Rows[0].AllowMerging = true;
            c1FlexGrid1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].AllowMerging = true;
            c1FlexGrid1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[0].AllowMerging = true;
            c1FlexGrid1.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[1].AllowMerging = true;
            c1FlexGrid1.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[2].AllowMerging = true;
            c1FlexGrid1.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[3].AllowMerging = true;
            c1FlexGrid1.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[4].AllowMerging = true;
            c1FlexGrid1.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[5].AllowMerging = true;
            c1FlexGrid1.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[6].AllowMerging = true;
            c1FlexGrid1.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[7].AllowMerging = true;
            c1FlexGrid1.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols[8].AllowMerging = true;
            c1FlexGrid1.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
  

            c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;


            c1FlexGrid1.Cols[0].Width = 50;
            c1FlexGrid1.Cols[1].Width = 175;
            c1FlexGrid1.Cols[2].Width = 175;
            c1FlexGrid1.Cols[3].Width = 175;
            c1FlexGrid1.Cols[4].Width = 175;
            c1FlexGrid1.Cols[5].Width = 175;
            c1FlexGrid1.Cols[6].Width = 175;
            c1FlexGrid1.Cols[7].Width = 175;
            c1FlexGrid1.Cols[8].Width = 175;
        





        }

             public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Edit":
                        txtEdit.Text = FrmView.listvar;
                        break;
                }

              
            }
                         catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
         }
            

        private void textBox6_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexPackingSlipNew_Leave(object sender, EventArgs e)
        {
           // Subtotal();
        }

        private void Subtotal()
        {

            FlexPackingSlipNew.Subtotal(AggregateEnum.Sum, 0, -1, 9, "TOTAL MATERIAL COST");
        }

        private void FlexPackingSlipNew_Enter(object sender, EventArgs e)
        {
           // Subtotal();
        }

        private void textBox8_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls5, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                textBox8.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String StrFlagtype)
        {

            if (BtnSubmit.Text == "&Submit")
            {
              //  CodeGen();
            }
            Blayer BL = new Blayer();

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtData4 = new DataTable();
            DataTable DtData5 = new DataTable();
            DataTable DtData6 = new DataTable();
            DataTable DtData7 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataTable DtAllocate6 = new DataTable();
            DataTable DtAllocate7 = new DataTable();

            string com = textBox1.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PARTNUMBER", typeof(string)));
            DtData.Columns.Add(new DataColumn("MATERIALDESCRIPTION", typeof(string)));
            DtData.Columns.Add(new DataColumn("QTY", typeof(string)));
            DtData.Columns.Add(new DataColumn("GROSSWEIGHT", typeof(string)));
            DtData.Columns.Add(new DataColumn("MATERIALWEIGHT", typeof(string)));

            DtData.Columns.Add(new DataColumn("MATERIALCOST", typeof(string)));
            DtData.Columns.Add(new DataColumn("RATE", typeof(string)));
            DtData.Columns.Add(new DataColumn("MATLCOST", typeof(string)));
            DtData.Columns.Add(new DataColumn("SCRAPREVENUE", typeof(string)));

            DtData.Columns.Add(new DataColumn("TOTALMATERIALCOST", typeof(string)));






            for (int i = 0; i < FlexPackingSlipNew.Rows.Count - 2; i++)
            {

                DRow = DtData.NewRow();
                DRow["PARTNUMBER"] = Convert.ToString(com);
                DRow["MATERIALDESCRIPTION"] = FlexPackingSlipNew[i + 2, 1];
                DRow["QTY"] = Convert.ToString(FlexPackingSlipNew[i + 2, 2]);
                DRow["GROSSWEIGHT"] = Convert.ToString(FlexPackingSlipNew[i + 2, 3]);
                DRow["MATERIALWEIGHT"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 4]);

                DRow["MATERIALCOST"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 5]);
                DRow["RATE"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 6]);
                DRow["MATLCOST"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 7]);
                DRow["SCRAPREVENUE"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 8]);
                DRow["TOTALMATERIALCOST"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 9]);
            
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            DataRow DRow1 = null;
            //DtData1.Columns.Add(new DataColumn("partno", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PARTNUMBER", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PROCESSDESCRIPTION", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SUPPLIERNAME", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SUPPLIERCOUNTRY", typeof(string)));

            DtData1.Columns.Add(new DataColumn("FinWt", typeof(string)));
            DtData1.Columns.Add(new DataColumn("UoM", typeof(string)));
            DtData1.Columns.Add(new DataColumn("COST", typeof(string)));
            DtData1.Columns.Add(new DataColumn("TOTALMATERIALCOST", typeof(string)));




            for (int i = 0; i < c1FlexGrid1.Rows.Count - 2; i++)
            {
                DRow1 = DtData1.NewRow();

                //    DRow["partno"] = Convert.ToString(com);
                DRow1["PARTNUMBER"] = c1FlexGrid1[i + 2, 1];
                DRow1["PROCESSDESCRIPTION"] = Convert.ToString(c1FlexGrid1[i + 2, 2]);
                DRow1["SUPPLIERNAME"] = Convert.ToString(c1FlexGrid1[i + 2, 3]);
                DRow1["SUPPLIERCOUNTRY"] = Convert.ToString(c1FlexGrid1[i + 2, 4]);

                DRow1["FinWt"] = Convert.ToDouble(c1FlexGrid1[i + 2, 5]);
                DRow1["UoM"] = Convert.ToDouble(c1FlexGrid1[i + 2, 6]);

                DRow1["COST"] = Convert.ToDouble(c1FlexGrid1[i + 2, 7]);

                DRow1["TOTALMATERIALCOST"] = Convert.ToDouble(c1FlexGrid1[i + 2, 8]);
    
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("PARTNUMBER", typeof(string)));
            DtData2.Columns.Add(new DataColumn("OPERATIONNAME", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EQUIPMENTNAME", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EQUIPMENTSPECIFICATION", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CYCLETIME", typeof(string)));
            DtData2.Columns.Add(new DataColumn("PIECESPERCYCLE", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LABOURS", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RATE", typeof(string)));
            DtData2.Columns.Add(new DataColumn("COST", typeof(string)));
            DtData2.Columns.Add(new DataColumn("BurdenRATE", typeof(string)));
            DtData2.Columns.Add(new DataColumn("burdenCOST", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SETUPTIME", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LOTRUNSIZE", typeof(string)));
            DtData2.Columns.Add(new DataColumn("setupCOST", typeof(string)));
            DtData2.Columns.Add(new DataColumn("TOTALPROCESSCOST", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Remarks", typeof(string)));
   


            for (int i = 0; i < c1FlexGrid2.Rows.Count - 3; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["PARTNUMBER"] = Convert.ToString(com);
                DRow2["OPERATIONNAME"] = Convert.ToString(c1FlexGrid2[i + 3, 1]);
                DRow2["EQUIPMENTNAME"] = Convert.ToString(c1FlexGrid2[i + 3, 2]);
                DRow2["EQUIPMENTSPECIFICATION"] = Convert.ToString(c1FlexGrid2[i + 3, 3]);
                DRow2["CYCLETIME"] = Convert.ToDouble(c1FlexGrid2[i + 3, 4]);

                DRow2["PIECESPERCYCLE"] = Convert.ToDouble(c1FlexGrid2[i + 3, 5]);
                DRow2["LABOURS"] = Convert.ToDouble(c1FlexGrid2[i + 3, 6]);
                DRow2["RATE"] = Convert.ToDouble(c1FlexGrid2[i + 3, 7]);
                DRow2["COST"] = Convert.ToString(c1FlexGrid2[i + 3, 8]);
                DRow2["BurdenRATE"] = Convert.ToString(c1FlexGrid2[i + 3, 9]);
                DRow2["burdenCOST"] = Convert.ToString(c1FlexGrid2[i + 3, 10]);
                DRow2["SETUPTIME"] = Convert.ToString(c1FlexGrid2[i + 3, 11]);
                DRow2["LOTRUNSIZE"] = Convert.ToString(c1FlexGrid2[i + 3, 12]);
                DRow2["setupCOST"] = Convert.ToString(c1FlexGrid2[i + 3, 13]);
                DRow2["TOTALPROCESSCOST"] = Convert.ToString(c1FlexGrid2[i + 3, 14]);
                DRow2["Remarks"] = Convert.ToString(c1FlexGrid2[i + 3, 15]);
              
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }


            DataRow DRow3 = null;
            DtData3.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            DtData3.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData3.Columns.Add(new DataColumn("PackingRate", typeof(string)));
            DtData3.Columns.Add(new DataColumn("id", typeof(string)));


            for (int i = 0; i < c1FlexGrid4.Rows.Count - 2; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["PartNumber"] = Convert.ToString(com);
                DRow3["PartName"] = c1FlexGrid4[i + 2, 1];
                DRow3["PackingRate"] = Convert.ToString(c1FlexGrid4[i + 2, 2]);


                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }




            //DataRow DRow4 = null;
            //DtData4.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("LOGISTICSName", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("LOGISTICSQty", typeof(string)));
            //DtData4.Columns.Add(new DataColumn("id", typeof(string)));


            //for (int i = 0; i < c1FlexGrid5.Rows.Count - 2; i++)
            //{
            //    DRow4 = DtData4.NewRow();
            //    DRow4["PartNumber"] = Convert.ToString(com);
            //    DRow4["LOGISTICSName"] = c1FlexGrid5[i + 2, 1];
            //    DRow4["LOGISTICSQty"] = Convert.ToString(c1FlexGrid5[i + 2, 2]);


            //    DtData4.Rows.Add(DRow4);
            //    DtAllocate4 = DtData4;
            //}




            DataRow DRow4 = null;
            DtData4.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            DtData4.Columns.Add(new DataColumn("LOGISTICSName", typeof(string)));
            DtData4.Columns.Add(new DataColumn("LOGISTICSQty", typeof(string)));
            DtData4.Columns.Add(new DataColumn("id", typeof(string)));


            for (int i = 0; i < c1FlexGrid8.Rows.Count - 2; i++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["PartNumber"] = Convert.ToString(com);
                DRow4["LOGISTICSName"] = c1FlexGrid8[i + 2, 1];
                DRow4["LOGISTICSQty"] = Convert.ToString(c1FlexGrid8[i + 2, 2]);


                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }

            DataRow DRow5 = null;
            DtData5.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            DtData5.Columns.Add(new DataColumn("TOOLINGAMMORTIZATIONCOSTName", typeof(string)));
            DtData5.Columns.Add(new DataColumn("TOOLINGCOSTQty", typeof(string)));
            DtData5.Columns.Add(new DataColumn("id", typeof(string)));


            for (int i = 0; i < c1FlexGrid6.Rows.Count - 2; i++)
            {
                DRow5 = DtData5.NewRow();
                DRow5["PartNumber"] = Convert.ToString(com);
                DRow5["TOOLINGAMMORTIZATIONCOSTName"] = c1FlexGrid6[i + 2, 1];
                DRow5["TOOLINGCOSTQty"] = Convert.ToString(c1FlexGrid6[i + 2, 2]);

              
                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }


            DataRow DRow6 = null;
            DtData6.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SGAPROFITName", typeof(string)));
            DtData6.Columns.Add(new DataColumn("SGAPROFITQty", typeof(string)));
            DtData6.Columns.Add(new DataColumn("id", typeof(string)));


            for (int i = 0; i < c1FlexGrid7.Rows.Count - 2; i++)
            {
                DRow6 = DtData6.NewRow();
                DRow6["PartNumber"] = Convert.ToString(com);
                DRow6["SGAPROFITName"] = c1FlexGrid7[i + 2, 1];
                DRow6["SGAPROFITQty"] = Convert.ToString(c1FlexGrid7[i + 2, 2]);


                DtData6.Rows.Add(DRow6);
                DtAllocate6 = DtData6;
            }

            DataRow DRow7 = null;
            DtData7.Columns.Add(new DataColumn("PartNumber", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TOTALBREAKDOWNName", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TOTALBREAKDOWNQty", typeof(string)));
            DtData7.Columns.Add(new DataColumn("id", typeof(string)));


            for (int i = 0; i < c1FlexGrid3.Rows.Count - 2; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["PartNumber"] = Convert.ToString(com);
                DRow7["TOTALBREAKDOWNName"] = c1FlexGrid3[i + 2, 1];
                DRow7["TOTALBREAKDOWNQty"] = Convert.ToString(c1FlexGrid3[i + 2, 2]);

       
                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }


            DtInsert = BL.CostEstimationNew(com.ToString(), textBox2.Text, textBox3.Text, textBox4.Text, textBox5.Text, textBox6.Text, textBox7.Text,
           textBox8.Text, textBox9.Text, SWOT_MFG.MdlAuto.StrUserName,
            StrFlagtype, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, DtAllocate6, DtAllocate7);



            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
         
             
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Stores", "Customer GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                textBox2.Clear();
                textBox3.Clear();
                textBox4.Clear();
                textBox5.Clear();
                textBox6.Clear();
                textBox7.Clear();
                textBox9.Clear();
                FlexPackingSlipNew.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid2.Rows.Count = 1;
                c1FlexGrid3.Rows.Count = 1;
                c1FlexGrid4.Rows.Count = 1;
                c1FlexGrid8.Rows.Count = 1;
                c1FlexGrid6.Rows.Count = 1;
                c1FlexGrid7.Rows.Count = 1;
            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FlexPackingSlipNew_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexPackingSlipNew.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexPackingSlipNew);
                    SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexPackingSlipNew.RowSel;
                int Col = FlexPackingSlipNew.ColSel;

                FlexPackingSlipNew.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexPackingSlipNew);
                SW.SWRowHeaderNocomp(FlexPackingSlipNew);
            }
        }

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid1.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid1);
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid1.RowSel;
                int Col = c1FlexGrid1.ColSel;

                c1FlexGrid1.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid1);
                SW.SWRowHeaderNocomp(c1FlexGrid1);
            }
        }

        private void c1FlexGrid2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid2.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid2);
                    SW.SWRowHeaderNocomp(c1FlexGrid2);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid2.RowSel;
                int Col = c1FlexGrid2.ColSel;

                c1FlexGrid2.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid2);
                SW.SWRowHeaderNocomp(c1FlexGrid2);
            }
        }

        private void c1FlexGrid4_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid4.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid4);
                    SW.SWRowHeaderNocomp(c1FlexGrid4);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid4.RowSel;
                int Col = c1FlexGrid4.ColSel;

                c1FlexGrid4.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid4);
                SW.SWRowHeaderNocomp(c1FlexGrid4);
            }
        }

        //private void c1FlexGrid5_KeyDown(object sender, KeyEventArgs e)
        //{
        //    if (e.KeyCode == Keys.F2)
        //    {
        //        if (c1FlexGrid5.Rows.Count > 1)
        //        {
        //            SW.C1RowDelete(c1FlexGrid5);
        //            SW.SWRowHeaderNocomp(c1FlexGrid5);
        //        }
        //    }
        //    //if (FlexGrdCustEnquiry.ColSel == 14)
        //    //{
        //    if (e.KeyCode == Keys.Delete)
        //    {
        //        int Row = c1FlexGrid5.RowSel;
        //        int Col = c1FlexGrid5.ColSel;

        //        c1FlexGrid5.Clear(ClearFlags.Content, Row, Col);

        //    }
        //    //}

        //    else if (e.KeyCode == Keys.F3)
        //    {
        //        SW.C1RowInsert(c1FlexGrid5);
        //        SW.SWRowHeaderNocomp(c1FlexGrid5);
        //    }
        //}

        private void c1FlexGrid6_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid6.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid6);
                    SW.SWRowHeaderNocomp(c1FlexGrid6);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid6.RowSel;
                int Col = c1FlexGrid6.ColSel;

                c1FlexGrid6.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid6);
                SW.SWRowHeaderNocomp(c1FlexGrid6);
            }
        }

        private void c1FlexGrid7_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid7.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid7);
                    SW.SWRowHeaderNocomp(c1FlexGrid7);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid7.RowSel;
                int Col = c1FlexGrid7.ColSel;

                c1FlexGrid7.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid7);
                SW.SWRowHeaderNocomp(c1FlexGrid7);
            }
        }

        private void c1FlexGrid3_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid3.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid3);
                    SW.SWRowHeaderNocomp(c1FlexGrid3);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid3.RowSel;
                int Col = c1FlexGrid3.ColSel;

                c1FlexGrid3.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid3);
                SW.SWRowHeaderNocomp(c1FlexGrid3);
            }
        }

            public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Edit":
                     //   SW.SWComSearch("Select PARTNUMBER,DATE from tbl_costesthd", "Edit", "PARTNUMBER", "DATE", this, "PART NUMBER", "PART DATE", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        SW.SWComSearch("select distinct PARTNUMBER,DATE from tbl_costesthd", "Edit", "PARTNUMBER", "DATE", this, "", "PART NUMBER", "PART DATE", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       // SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        private void txtEdit_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CostEsti");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectCostEst("", "FillGrid");
            FlexGrdEPackingS.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlexGrdEPackingS.Rows.Add();
                    FlexGrdEPackingS[y, 1] = dt.Rows[i]["PARTNUMBER"].ToString();
                    FlexGrdEPackingS[y, 2] = dt.Rows[i]["PARTNAME"].ToString(); 
                    FlexGrdEPackingS[y, 3] = dt.Rows[i]["MANUFACTURINGLOCATION"].ToString();

                }
                SW.SWRowHeaderNocomp(FlexGrdEPackingS);
            }
        }

        public void DisplayHeaderTable(String PackingSlipNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCostEst(PackingSlipNo, "Selecthd");
                if (dt.Rows.Count > 0)
                {
                    textBox1.Text = dt.Rows[0]["PARTNUMBER"].ToString();
                    textBox2.Text = dt.Rows[0]["PARTNAME"].ToString();
                    textBox3.Text = dt.Rows[0]["LIFEVOLUME"].ToString();
                    textBox4.Text = dt.Rows[0]["ANNUALVOLUME"].ToString();
                    textBox5.Text = dt.Rows[0]["MONTHLYVOLUME"].ToString();
                    textBox6.Text = dt.Rows[0]["MANUFACTURINGLOCATION"].ToString();
                    textBox7.Text = dt.Rows[0]["LOCALCURRENCY"].ToString();
                    textBox8.Text = SW.SWGet_Name("DATE", "tbl_costesthd", "PARTNUMBER", dt.Rows[0]["PARTNUMBER"].ToString());
                    textBox9.Text = dt.Rows[0]["PREPAREDBY"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayDtTable1(String PackingSlipNo)
        {
            try
            {
                //FlexPackingSlipNew.Rows.Count = 2;
                GrdFill();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt1");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlexPackingSlipNew.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        FlexPackingSlipNew.Rows.Add();
                        FlexPackingSlipNew[y, 1] = Dt.Rows[i]["MATERIALDESCRIPTION"].ToString();
                        FlexPackingSlipNew[y, 2] = Dt.Rows[i]["QTY"].ToString();
                        FlexPackingSlipNew[y, 3] = Dt.Rows[i]["GROSSWEIGHT"].ToString();
                        FlexPackingSlipNew[y, 4] = Dt.Rows[i]["MATERIALWEIGHT"].ToString();
            
                        FlexPackingSlipNew[y, 5] = Dt.Rows[i]["MATERIALCOST"].ToString();
                        FlexPackingSlipNew[y, 6] = Dt.Rows[i]["RATE"].ToString();
                        FlexPackingSlipNew[y, 7] = Dt.Rows[i]["MATLCOST"].ToString();
                        FlexPackingSlipNew[y, 8] = Dt.Rows[i]["SCRAPREVENUE"].ToString();
                        FlexPackingSlipNew[y, 9] = Dt.Rows[i]["TOTALMATERIALCOST"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayDtTable2(String PackingSlipNo)
        {
            try
            {
                //FlexPackingSlipNew.Rows.Count = 2;
                GrdFill1();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt2");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid1.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[y, 1] = Dt.Rows[i]["PARTNUMBER"].ToString();
                        c1FlexGrid1[y, 2] = Dt.Rows[i]["PROCESSDESCRIPTION"].ToString();
                        c1FlexGrid1[y, 3] = Dt.Rows[i]["SUPPLIERNAME"].ToString();
                        c1FlexGrid1[y, 4] = Dt.Rows[i]["SUPPLIERCOUNTRY"].ToString();
                        c1FlexGrid1[y, 5] = Dt.Rows[i]["FinWt"].ToString();
                        c1FlexGrid1[y, 6] = Dt.Rows[i]["UoM"].ToString();
                        c1FlexGrid1[y, 7] = Dt.Rows[i]["COST"].ToString();
                        c1FlexGrid1[y, 8] = Dt.Rows[i]["TOTALMATERIALCOST"].ToString();
                
                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid1);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void DisplayDtTable3(String PackingSlipNo)
        {
            try
            {
              
                GrdFill2();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt3");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid2.Rows.Count = 3;
                    for (int i = 0, y = 3; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid2.Rows.Add();
                        c1FlexGrid2[y, 1] = Dt.Rows[i]["OPERATIONNAME"].ToString();
                        c1FlexGrid2[y, 2] = Dt.Rows[i]["EQUIPMENTNAME"].ToString();
                        c1FlexGrid2[y, 3] = Dt.Rows[i]["EQUIPMENTSPECIFICATION"].ToString();
                        c1FlexGrid2[y, 4] = Dt.Rows[i]["CYCLETIME"].ToString();
                        c1FlexGrid2[y, 5] = Dt.Rows[i]["PIECESPERCYCLE"].ToString();
                        c1FlexGrid2[y, 6] = Dt.Rows[i]["LABOURS"].ToString();
                        c1FlexGrid2[y, 7] = Dt.Rows[i]["RATE"].ToString();
                        c1FlexGrid2[y, 8] = Dt.Rows[i]["COST"].ToString();
                        c1FlexGrid2[y, 9] = Dt.Rows[i]["BurdenRATE"].ToString();
                        c1FlexGrid2[y, 10] = Dt.Rows[i]["burdenCOST"].ToString();
                        c1FlexGrid2[y, 11] = Dt.Rows[i]["SETUPTIME"].ToString();
                        c1FlexGrid2[y, 12] = Dt.Rows[i]["LOTRUNSIZE"].ToString();
                        c1FlexGrid2[y, 13] = Dt.Rows[i]["setupCOST"].ToString();
                        c1FlexGrid2[y, 14] = Dt.Rows[i]["TOTALPROCESSCOST"].ToString();
                        c1FlexGrid2[y, 15] = Dt.Rows[i]["Remarks"].ToString();
                    
                        


                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid2);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void DisplayDtTable4(String PackingSlipNo)
        {
            try
            {

                GrdFill4();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt4");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid4.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid4.Rows.Add();
                        c1FlexGrid4[y, 1] = Dt.Rows[i]["PartName"].ToString();
                        c1FlexGrid4[y, 2] = Dt.Rows[i]["PackingRate"].ToString();
           

                       }
                    SW.SWRowHeaderNocomp(c1FlexGrid4);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        //private void DisplayDtTable5(String PackingSlipNo)
        //{
        //    try
        //    {

        //        GrdFill5();


        //        DataTable Dt = new DataTable();
        //        Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt5");
        //        int row = Dt.Rows.Count;
        //        if (Dt.Rows.Count > 0)
        //        {
        //            c1FlexGrid5.Rows.Count = 3;
        //            for (int i = 0, z = 3; i < Dt.Rows.Count; i++, z++)
        //            {
        //                c1FlexGrid5.Rows.Add();
        //                c1FlexGrid5[z, 1] = Dt.Rows[i]["LOGISTICSName"].ToString();
        //                c1FlexGrid5[z, 2] = Dt.Rows[i]["LOGISTICSQty"].ToString();


        //            }
        //            SW.SWRowHeaderNocomp(c1FlexGrid5);
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}


        private void DisplayDtTable5(String PackingSlipNo)
        {
            try
            {

                GrdFill5();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt5");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid8.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid8.Rows.Add();
                        c1FlexGrid8[y, 1] = Dt.Rows[i]["LOGISTICSName"].ToString();
                        c1FlexGrid8[y, 2] = Dt.Rows[i]["LOGISTICSQty"].ToString();


                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid8);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayDtTable6(String PackingSlipNo)
        {
            try
            {

                GrdFill6();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt6");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid6.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid6.Rows.Add();
                        c1FlexGrid6[y, 1] = Dt.Rows[i]["TOOLINGAMMORTIZATIONCOSTName"].ToString();
                        c1FlexGrid6[y, 2] = Dt.Rows[i]["TOOLINGCOSTQty"].ToString();


                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid6);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayDtTable7(String PackingSlipNo)
        {
            try
            {

                GrdFill7();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt7");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid7.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid7.Rows.Add();
                        c1FlexGrid7[y, 1] = Dt.Rows[i]["SGAPROFITName"].ToString();
                        c1FlexGrid7[y, 2] = Dt.Rows[i]["SGAPROFITQty"].ToString();


                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid7);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void DisplayDtTable8(String PackingSlipNo)
        {
            try
            {

                GrdFill3();


                DataTable Dt = new DataTable();
                Dt = BL.SelectCostEst(PackingSlipNo, "SelectDt8");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    c1FlexGrid3.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        c1FlexGrid3.Rows.Add();
                        c1FlexGrid3[y, 1] = Dt.Rows[i]["TOTALBREAKDOWNName"].ToString();
                        c1FlexGrid3[y, 2] = Dt.Rows[i]["TOTALBREAKDOWNQty"].ToString();


                    }
                    SW.SWRowHeaderNocomp(c1FlexGrid3);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdEPackingS_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdEPackingS.MouseRow > 0)
                {

                    for (int i = 0; i < FlexGrdEPackingS.Rows.Count - 1; i++)
                    {
                        int Selectedrow = FlexGrdEPackingS.Row;
                        if (Selectedrow >= 1)
                        {
                            if (Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]) != "")
                            {
                                if (FlexGrdEPackingS.ColSel == 4)
                                {
                                    SW.SetFunctionalrights("Marketing", "CostEstimation");
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                         
                                    DisplayHeaderTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable1(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable2(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable3(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable4(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                  DisplayDtTable5(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable6(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable7(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable8(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    tabControl1.SelectedTab = Add;
                                    SW.SWFormButtonStatus(this, "Update");
                                    FlexGrdEPackingS.Col = 1;
                                }
                                else if (FlexGrdEPackingS.ColSel == 5)
                                {
                                    SW.SetFunctionalrights("Marketing", "Packing Slip");
                                    if (MdlAuto.StrDelete == "0")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                    FlexGrdEPackingS.Col = 1;
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {

                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectCostEst(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]), "Delete");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                
                                            FillGrid();
                                        
                                            FlexGrdEPackingS.Col = 1;
                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }

                                    }

                                }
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                   
                }
                else
                {

                    if (StrAction == "Cancel")
                    {
                        FlexPackingSlipNew.Rows.Count = 1;
                        FlexPackingSlipNew.Rows.Count = 2;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FillGrid();
                       

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectCostEst("", "ShowAll");
            FlexGrdEPackingS.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlexGrdEPackingS.Rows.Add();
                    FlexGrdEPackingS[y, 1] = dt.Rows[i]["PARTNUMBER"].ToString();
                    FlexGrdEPackingS[y, 2] = dt.Rows[i]["PARTNAME"].ToString();
                    FlexGrdEPackingS[y, 3] = dt.Rows[i]["MANUFACTURINGLOCATION"].ToString();

                }
                SW.SWRowHeaderNocomp(FlexGrdEPackingS);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void c1FlexGrid8_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (c1FlexGrid8.Rows.Count > 1)
                {
                    SW.C1RowDelete(c1FlexGrid8);
                    SW.SWRowHeaderNocomp(c1FlexGrid8);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = c1FlexGrid8.RowSel;
                int Col = c1FlexGrid8.ColSel;

                c1FlexGrid8.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(c1FlexGrid8);
                SW.SWRowHeaderNocomp(c1FlexGrid8);
            }
        }

   

    }
}
