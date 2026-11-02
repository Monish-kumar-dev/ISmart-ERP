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
    public partial class FrmProdSummaryOpeartionMonth : Form
    {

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
        public FrmProdSummaryOpeartionMonth()
        {
            InitializeComponent();
        }

        private void BtnAction_Click(object sender, EventArgs e)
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
            DataRow DRows1 = null;
            DataTable DtDataAcc1 = new DataTable();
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
                    string str = (string)ChklistShift.Items[i];
                    DRows1 = DtDataAcc1.NewRow();
                    DRows1["Shift"] = str;
                    DtDataAcc1.Rows.Add(DRows1);
                    DtAllocateAcc1 = DtDataAcc1;
                }
                else
                {
                    string str = (string)ChklistShift.Items[i];
                }
            }
            dt = BL.SelectProdSummOpMonth(Cmbmonth.Text, TxtYear.Text, "Opearation", DtDataAcc, DtDataAcc1);
            dt1 = BL.SelectProdSummOpMonth((Cmbmonth.SelectedIndex + 1).ToString(), TxtYear.Text, "Date", DtDataAcc, DtDataAcc1);
            dt2 = BL.SelectProdSummOpMonth(Cmbmonth.Text, TxtYear.Text, "OperationData", DtDataAcc, DtDataAcc1);

            GrdSummary.Rows = 4;
            GrdSummary.FixedRows = 4;
            GrdSummary.Cols= 3;
            GrdSummary.FixedCols = 3;

            GrdSummary[0, 0] = "SL No";
            GrdSummary[1, 0] = "SL No";
            GrdSummary[2, 0] = "SL No";
            GrdSummary[3, 0] = "SL No";

            GrdSummary[0, 1] = "Date";
            GrdSummary[1, 1] = "Date";
            GrdSummary[2, 1] = "Date";
            GrdSummary[3, 1] = "Date";

            GrdSummary[0, 2] = "Days ";
            GrdSummary[1, 2] = "Days ";
            GrdSummary[2, 2] = "Days ";
            GrdSummary[3, 2] = "Days ";

           

            if (dt.Rows.Count > 0)
            {
               
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSummary.Cols = GrdSummary.Cols + 1;
                    GrdSummary[0, GrdSummary.Cols - 1] = dt.Rows[i]["OperationName"].ToString();
                    GrdSummary[1, GrdSummary.Cols - 1] = dt.Rows[i]["CustomerPartNo"].ToString();
                    GrdSummary[2, GrdSummary.Cols - 1] = dt.Rows[i]["RetItemCode"].ToString();
                    GrdSummary[3, GrdSummary.Cols - 1] = dt.Rows[i]["RetItemName"].ToString();
                }
            }
            GrdSummary.Cols = GrdSummary.Cols + 1;
            GrdSummary[0, GrdSummary.Cols - 1] = "TOTAL";
            GrdSummary[1, GrdSummary.Cols - 1] = "TOTAL";
            GrdSummary[2, GrdSummary.Cols - 1] = "TOTAL";
            GrdSummary[3, GrdSummary.Cols - 1] = "TOTAL";
            int colscount = GrdSummary.Cols;
            if (dt.Rows.Count > 0)
            {
                for (int l = 0; l < dt1.Rows.Count; l++)
                {
                    GrdSummary.Rows = GrdSummary.Rows + 1;
                    GrdSummary[GrdSummary.Rows - 1, 0] = l + 1;
                    GrdSummary[GrdSummary.Rows - 1, 1] = dt1.Rows[l]["Alldays"].ToString();
                    GrdSummary[GrdSummary.Rows - 1, 2] = dt1.Rows[l]["Day"].ToString();
                    if (dt2.Rows.Count > 0)
                    {
                        for (int k = 3; k < colscount; k++)
                        {
                            var Results1 = from row in dt2.AsEnumerable()
                                           where ((row.Field<string>("OperationName") == Convert.ToString(GrdSummary[0, k])) && (row.Field<string>("RetItemCode") == Convert.ToString(GrdSummary[2, k])) && (row.Field<string>("ProductionDate") == Convert.ToString(GrdSummary[GrdSummary.Rows - 1, 1])))
                                             select row;
                            DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                GrdSummary[GrdSummary.Rows - 1, k] = Math.Round(Convert.ToDouble(Found1.Rows[0]["prdQty"].ToString()));
                               
                               GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, k, GrdSummary.Rows - 1, k, Color.White);
                            }
                            else
                            {
                               // GrdSummary[GrdSummary.Rows - 1, k] = "0.00";
                                GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdSummary.Rows - 1, k, GrdSummary.Rows - 1, k, Color.White);
                            }
                        }
                    }



                }
            }
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdSummary.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            GrdSummary.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, GrdSummary.Cols - 1, GrdSummary.Rows - 1, GrdSummary.Cols - 1, Color.Lavender);
        
         
            //for (int c = 3; c < GrdSummary.Rows - 1; c++)
            //{
            //    GrdSummary.Subtotal(AggregateEnum.Sum, 1, -1, c, "Total");
            //    GrdSummary.SubtotalPosition = SubtotalPositionEnum.BelowData;

            //}
            for (int c = 2; c < GrdSummary.Cols; c++)
            {
                GrdSummary.Subtotal(AggregateEnum.Sum, 0, -1, c, "Total");
                GrdSummary.SubtotalPosition = SubtotalPositionEnum.BelowData;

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
            GrdSummary.AutoSizeCols();
            GrdSummary.set_MergeRow(0, true);
            GrdSummary.set_MergeRow(1, true);
            GrdSummary.set_MergeCol(0, true);
            GrdSummary.set_MergeCol(1, true);
            GrdSummary.set_MergeCol(2, true);
            GrdSummary.set_MergeCol(GrdSummary.Cols-1, true);
            
          
            }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void GrdSummary_Click(object sender, EventArgs e)
        {

        }

        private void FrmProdSummaryOpeartionMonth_Load(object sender, EventArgs e)
        {
            string S= Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text= Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S)-1;
            SW.SWFormColor(this);
            CategoryList();
            Shift();
            ChkCategoryAll.Checked = true;
        }
        private void Shift()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "SHIFT", DtTmp, dt,dt);
            if (dt45.Rows.Count > 0)
            {
                ChklistShift.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChklistShift.Items.Add(dt45.Rows[i]["MachineNo"].ToString());
                }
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
        private void CategoryList()
        {
            DataTable DtTmp = new DataTable();
            DataTable DtTmp1 = new DataTable();
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectProductionOperationMonth(Cmbmonth.Text, TxtYear.Text, "Opearation", DtTmp,DtTmp,dt);
            if (dt45.Rows.Count > 0)
            {
                ChkListCategory.Items.Clear();

                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCategory.Items.Add(dt45.Rows[i]["OperationName"].ToString());
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            GrdSummary.Rows = 1;
            string S = Convert.ToDateTime(SW.SWDateNow()).ToString("MM");
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            Cmbmonth.SelectedIndex = Convert.ToInt16(S) - 1;
            SW.SWFormColor(this);
            CategoryList();
            Shift();
            ChkCategoryAll.Checked = true;
        }

        private void ChkShift_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkShift.Checked == true)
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
       



    }
}
