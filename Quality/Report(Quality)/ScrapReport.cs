using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class ScrapReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        Blayer BL = new Blayer();      
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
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
        public ScrapReport()
        {
            InitializeComponent();
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
           LoadReport();
           sShow();
           
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
           
           
            GridTrade.Rows = 1;
            SW1.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            txtItemCode.Clear();
            TxtItemName.Clear();
            Txtcategory.Clear();
            TxtCategoryCode.Clear();
            TxtItemName.Clear();
            txtItemCode.Clear();
            txtlocation.Clear();
            Txtlocationcode.Clear();
            filter();
            CmbExport.SelectedIndex = 0;
            comboBox2.SelectedIndex = 0;
          
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridTrade.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridTrade.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridTrade.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
           
        }
       
       

        private void TradeReport_Load(object sender, EventArgs e)
        {
            SW1.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            CmbExport.SelectedIndex = 0;
            filter();
        }


        public void LoadReport()
        {
            try
            {
                if (comboBox1.Text == "Scrap Report")
                {
                    if (SW.ValidateForm(this))
                    {
                        DataTable dt = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        DataTable dtLoad = new DataTable();
                        GridTrade.Cols = 6;
                        GridTrade.Rows = 1;


                        if (txtItemCode.Text == "")
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessHd","");
                        }
                        else
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessHd","");

                        }
                        if (txtItemCode.Text == "")
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess","");

                        }
                        else
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess","");
                        }


                     


                        if (dt.Rows.Count > 0)
                        {
                            GridTrade.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            GridTrade.Tree.Style = TreeStyleFlags.CompleteLeaf;
                            GridTrade.Tree.Column = 0;
                            //set merging, dragging and freezing permissions
                            GridTrade.AllowMerging = AllowMergingEnum.RestrictCols;
                            GridTrade.AllowDragging = AllowDraggingEnum.Columns;
                            GridTrade.AllowFreezing = AllowFreezingEnum.Both;
                            GridTrade.AutoSizeCols();


                            GridTrade[0, 0] = "Item Code";
                            GridTrade[0, 1] = "Item Name";
                            GridTrade[0, 2] = "Scrap Qty";
                            GridTrade[0, 3] = "Unit Value";
                            GridTrade[0, 4] = "Scrap Value";
                            GridTrade[0, 5] = "Reason for Scrap";


                            GridTrade.OutlineCol = 0;

                            GridTrade.set_ColWidth(0, 175);
                            GridTrade.set_ColWidth(1, 225);
                            GridTrade.set_ColWidth(2, 150);
                            GridTrade.set_ColWidth(3, 150);
                            GridTrade.set_ColWidth(4, 150);
                            GridTrade.set_ColWidth(5, 275);
                            //GridTrade[0, 7] = "Tax Amount";
                            //GridTrade[0, 8] = "Scheme Amount";
                            //GridTrade[0, 9] = "Cash Discount";
                            //GridTrade[0, 10] = "Special Discount 1";
                            //GridTrade[0, 11] = "Special Discount 2";
                            //GridTrade[0, 12] = "SchemeQty";
                            //GridTrade[0, 13] = "Effective Qty Incentive";


                            //*** Level One ***//
                            int j = 0;
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {

                                GridTrade.Rows = GridTrade.Rows + 1;
                                GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                                GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                                GridTrade[GridTrade.Rows - 1, 0] = dt.Rows[i]["ItemCode"].ToString();
                                GridTrade[GridTrade.Rows - 1, 1] = dt.Rows[i]["ItemName"].ToString();
                                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.LavenderBlush);
                              //  GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.Black);
                                double Value = 0.00, Value1 = 0.00, Value2 = 0.00, Value3 = 0.00;
                                int count = 0;
                                if (dtL1.Rows.Count > 0)
                                {

                                    for (int k = 0; k < dtL1.Rows.Count; k++)
                                    {
                                        if (dt.Rows[i]["ItemCode"].ToString() == dtL1.Rows[k]["ItemCode"].ToString())
                                        {
                                            GridTrade.Rows = GridTrade.Rows + 1;
                                            GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                            GridTrade[GridTrade.Rows - 1, 2] = dtL1.Rows[k]["Qty"].ToString();
                                            DataTable Porate = new DataTable();
                                            Porate = BL.SelectScrapDetail("", dtL1.Rows[k]["ItemCode"].ToString(), "", "", "", "Porate", "");
                                            if (Porate.Rows.Count > 0)
                                            {
                                                GridTrade[GridTrade.Rows - 1, 3] = Porate.Rows[0]["Rate"].ToString();
                                            }

                                            double Qty=Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 2]);
                                            double rate=Convert.ToDouble( GridTrade[GridTrade.Rows - 1, 3]);
                                            double Amount=Qty *rate;
                                            GridTrade[GridTrade.Rows - 1, 4] = SW.STRndFormatNo(Amount, 2);
                                            if (dtL1.Rows[k]["ReasonName"].ToString() == "")
                                            {
                                                GridTrade[GridTrade.Rows - 1, 5] = "";
                                            }
                                            else
                                            {
                                                GridTrade[GridTrade.Rows - 1, 5] = dtL1.Rows[k]["ReasonName"].ToString();
                                            }
                                            Value = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 2]);
                                            Value1 = SW.STRndFormatNo(Value1, 2) + SW.STRndFormatNo(Value, 2);
                                            Value2 = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 4]);
                                            Value3 = SW.STRndFormatNo(Value3, 2) + SW.STRndFormatNo(Value2, 2);

                                            count = count + 1;
                                        }
                                        //GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                                        //GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.DarkBlue);
                                        ////GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                                    }

                                }
                                GridTrade[GridTrade.Rows - count - 1, 2] = SW.STRndFormatNo(Value1, 2);
                                GridTrade[GridTrade.Rows - count - 1, 4] = SW.STRndFormatNo(Value3, 2);
                            }
                            j++;
                        }
                        else
                        {
                            MessageBox.Show("No Data in Selected Category", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        }
                        for (int i = 1; i < GridTrade.Rows - 1; i++)
                        {
                            if (GridTrade.get_IsSubtotal(i) != true)
                            {
                                GridTrade.set_IsCollapsed(i, true);
                            }
                        }

                    }

                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        DataTable dt = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        DataTable dtL3 = new DataTable();
                        DataTable dtLoad = new DataTable();
                        GridTrade.Cols = 11;
                        GridTrade.Rows = 1;
                        Double TotalRejQty = 0, TotalRecQty = 0, totRej = 0, totRec = 0, totPrice = 0;
                        if (txtItemCode.Text == "" && comboBox2.Text == "")
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejHd", "");
                        }
                        else if (txtItemCode.Text != "" && comboBox2.Text == "")
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejHd", "");

                        }
                        else if (txtItemCode.Text == "" && comboBox2.Text != "")
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejHd", comboBox2.Text);

                        }
                        else if (txtItemCode.Text != "" && comboBox2.Text != "")
                        {
                            dt = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejHd", comboBox2.Text);

                        }


                        if (txtItemCode.Text == "" && comboBox2.Text == "")
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejDt", "");

                        }
                        else if (txtItemCode.Text != "" && comboBox2.Text == "")
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejDt", "");
                        }
                        else if (txtItemCode.Text == "" && comboBox2.Text != "")
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, "", TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejDt", comboBox2.Text);
                        }
                        else if (txtItemCode.Text != "" && comboBox2.Text != "")
                        {
                            dtL1 = BL.SelectScrapDetail(Txtlocationcode.Text, txtItemCode.Text, TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessRejDt", comboBox2.Text);
                        }
                        if (dt.Rows.Count > 0)
                        {
                            GridTrade.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            GridTrade.Tree.Style = TreeStyleFlags.CompleteLeaf;
                            GridTrade.Tree.Column = 0;
                           
                            //set merging, dragging and freezing permissions
                            GridTrade.AllowMerging = AllowMergingEnum.RestrictCols;
                            GridTrade.AllowDragging = AllowDraggingEnum.Columns;
                            GridTrade.AllowFreezing = AllowFreezingEnum.Both;
                            GridTrade.AutoSizeCols();


                            GridTrade[0, 0] = "Vendor Code ";
                            GridTrade[0, 1] = "Vendor Name";
                            GridTrade[0, 2] = "Item Code";
                            GridTrade[0, 3] = "Item Name";
                            GridTrade[0, 4] = "Received Qty";
                            GridTrade[0, 5] = "Rejected Qty";
                            GridTrade[0, 6] = "Rejection(%)";
                            GridTrade[0, 7] = "Unit Price";
                            GridTrade[0, 8] = "Rejected Price";
                            GridTrade[0, 9] = "Reason For Rejection";
                            GridTrade[0, 10] = "Reason Wise Qty";
                            GridTrade.OutlineCol = 0;

                            GridTrade.set_ColWidth(0, 120);
                            GridTrade.set_ColWidth(1, 220);
                            GridTrade.set_ColWidth(2, 130);
                            GridTrade.set_ColWidth(3, 130);
                            GridTrade.set_ColWidth(4, 130);
                            GridTrade.set_ColWidth(5, 130);
                            GridTrade.set_ColWidth(6, 130);
                            GridTrade.set_ColWidth(7, 130);
                            GridTrade.set_ColWidth(8, 130);
                            GridTrade.set_ColWidth(9, 200);
                            GridTrade.set_ColWidth(10, 130);
                            int j = 0;
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {

                                GridTrade.Rows = GridTrade.Rows + 1;
                                GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                                GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                                GridTrade[GridTrade.Rows - 1, 0] = dt.Rows[i]["vendorCode"].ToString();
                                GridTrade[GridTrade.Rows - 1, 1] = dt.Rows[i]["vendorName"].ToString();
                                //GridTrade[GridTrade.Rows - 1, 5] = dt.Rows[i]["RC"].ToString();
                                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                                GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.LavenderBlush);
                              //  GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.Black);
                               //karthi21042017
                                // double Value = 0.00, Value1 = 0.00;
                                int count = 0,c=0;
                                if (dtL1.Rows.Count > 0)
                                {
                                    totRej = 0;
                                    totRec = 0;
                                    totPrice = 0;
                                    for (int k = 0; k < dtL1.Rows.Count; k++)
                                    {
                                       
                                        if (dt.Rows[i]["vendorCode"].ToString() == dtL1.Rows[k]["vendorCode"].ToString())
                                        {
                                            double AA = 0.00, BB = 0.00, CC = 0.00;
                                            GridTrade.Rows = GridTrade.Rows + 1;
                                            GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                            GridTrade[GridTrade.Rows - 1, 2] = dtL1.Rows[k]["ItemCode"].ToString();
                                            GridTrade[GridTrade.Rows - 1, 3] = dtL1.Rows[k]["ItemName"].ToString();
                                           
                                            Double  qty = Convert.ToDouble(dtL1.Rows[k]["receivedQty"].ToString());
                                            
                                            GridTrade[GridTrade.Rows - 1, 4] = dtL1.Rows[k]["receivedQty"].ToString();
                                            GridTrade[GridTrade.Rows - 1, 5] = dtL1.Rows[k]["RejQty"].ToString();
                                            AA = Convert.ToDouble(dtL1.Rows[k]["RejQty"].ToString());
                                            BB = Convert.ToDouble(dtL1.Rows[k]["receivedQty"].ToString());

                                            totRej =totRej+ AA;
                                            totRec = totRec + BB;
                                         

                                            GridTrade[GridTrade.Rows - 1, 6] =SW.STRndFormatNo((Convert.ToDouble(dtL1.Rows[k]["RejQty"].ToString()) / Convert.ToDouble(dtL1.Rows[k]["receivedQty"].ToString()) * 100),2);
                                            DataTable Porate = new DataTable();
                                            string Type = SW.SWGet_Name("PartyType","tbl_VendorHd", "PartyCode", dt.Rows[i]["vendorCode"].ToString());
                                            if (Type == "Supplier" || Type == "Both")
                                            {
                                                Porate = BL.SelectScrapDetail("", dtL1.Rows[k]["ItemCode"].ToString(), "", "", "", "Porate", "");

                                                if (Porate.Rows.Count > 0)
                                                {
                                                    GridTrade[GridTrade.Rows - 1, 7] = Porate.Rows[0]["Rate"].ToString();
                                                    double Qty = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 5]);
                                                    double rate = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 7]);
                                                    double Amount = Qty * rate;

                                                    GridTrade[GridTrade.Rows - 1, 8] = SW.STRndFormatNo(Amount, 2);
                                                    CC = Convert.ToDouble(GridTrade[GridTrade.Rows - 1, 8]);
                                                    totPrice = totPrice + CC;

                                                }
                                            }

                                            else
                                            {
                                                GridTrade[GridTrade.Rows - 1, 7] = "";
                                                GridTrade[GridTrade.Rows - 1, 8] = "";
                                            }
                                                

                                            

                                            dtL2 = BL.SelectScrapDetail(Txtlocationcode.Text, dtL1.Rows[k]["ItemCode"].ToString(), TxtCategoryCode.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessReason", dt.Rows[i]["vendorCode"].ToString());
                                            if (dtL2.Rows.Count > 0)
                                            {
                                                
                                                for (int m = 0; m < dtL2.Rows.Count; m++)
                                                {
                                                    if (dtL2.Rows[m]["ItemCode"].ToString() == dtL1.Rows[k]["ItemCode"].ToString())


                                                    GridTrade.Rows = GridTrade.Rows + 1; 
                                                    GridTrade[GridTrade.Rows - 1, 9] = dtL2.Rows[m]["ReasonName"].ToString();
                                                    GridTrade[GridTrade.Rows - 1, 10] = dtL2.Rows[m]["returntoparty"].ToString();
                                                    count = count + 1;

                                                }
                                                
                                            }





                                            c = c + 1;
                                        }
                                       
                                        //GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                                        //GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.DarkBlue);
                                        //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                                    }
                                   
                                }

                                GridTrade[GridTrade.Rows - count -c- 1, 5] = SW.STRndFormatNo(totRej, 2);
                                GridTrade[GridTrade.Rows - count - c - 1, 4] = SW.STRndFormatNo(totRec, 2);
                                GridTrade[GridTrade.Rows - count - c - 1, 8] = SW.STRndFormatNo(totPrice, 2);

                            }
                            j++;
                        }
                        else
                        {
                            MessageBox.Show("No Data in Selected Category", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        }
                        for (int i = 1; i < GridTrade.Rows - 1; i++)
                        {
                            if (GridTrade.get_IsSubtotal(i) != true)
                            {
                                GridTrade.set_IsCollapsed(i, true);
                            }
                        }
                        
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

      

      
        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP6.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
           if(DTP5.Text!="")
           {
            TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
           }
        }

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
            //SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
             //SW.CheckDate(TxtFrom, TxtTo);
             //if (TxtFrom.Text.Length == 10)
             //{

             //  if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
             //    {
             //        MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
             //        TxtFrom.Clear();
             //    }
             //}
           
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
           // SW.CheckDate(TxtFrom,TxtTo);
        }

        private void TxtToDate_Enter(object sender, EventArgs e)
        {
            //SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            //if (TxtTo.Text != "")
            //{
            //    if (SW.ValidateLeafYear(TxtTo) == false)
            //    {
            //         SW.CheckDate(TxtFrom, TxtTo);
            //         if (TxtTo.Text.Length == 10)
            //         {

                         //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //             {
            //                 TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //             }
            //         }
            //    }

            //    else
            //    {
            //        MessageBox.Show("Invalidate Date");
            //        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    }
            //}
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void ChkListCat_Leave(object sender, EventArgs e)
        {
           
        }

        private void ChkListCat_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            
        }

        private void TradeReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

      

        private void state_SelectedIndexChanged(object sender, EventArgs e)
        {
           
            GridTrade.Rows = 0;
            GridTrade.Rows = 1;
          
        }

        private void GridTrade_Click(object sender, EventArgs e)
        {

        }

        private void Txtcategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (txtlocation.Text != "Press F1 For Choose")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please select the Location",SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtlocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                    FrmV.ShowDialog(this);
                
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Click(object sender, EventArgs e)
        {
          
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                       
                    case "Location":
                        if (comboBox1.Text == "Scrap Report")
                        {
                        SW.SWComSearch("Marketcallsearch1", "ScrapLoation", "Location",TxtFrom.Text,TxtTo.Text, "", "", "", "", "", "", "");
                        
                        }
                        else

                        {
                            SW.SWComSearch("Marketcallsearch1", "RejectLocation", "Location", TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "", "");
                        }
                        break;

                    case "Category":
                        if (comboBox1.Text == "Scrap Report")
                        {
                            SW.SWComSearch("Marketcallsearch1", "ScrapCategory", "Category", TxtFrom.Text, TxtTo.Text, Txtlocationcode.Text, "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("Marketcallsearch1", "RejectCategory", "Category", TxtFrom.Text, TxtTo.Text, Txtlocationcode.Text, "", "", "", "", "", "");
                        }
                        break;

                    case "Item":
                        if (comboBox1.Text == "Scrap Report")
                        {
                            SW.SWComSearch("Marketcallsearch1", "ScrapItem", "Item", TxtFrom.Text, TxtTo.Text, Txtlocationcode.Text, TxtCategoryCode.Text, "", "", "", "", "");
                        }
                        else
                        {
                            if (comboBox2.Text != "")
                            {
                                SW.SWComSearch("Marketcallsearch1", "RejectItem", "Item", TxtFrom.Text, TxtTo.Text, Txtlocationcode.Text, TxtCategoryCode.Text, comboBox2.Text, "", "", "", "");
                            }
                            else
                            {
                                SW.SWComSearch("Marketcallsearch1", "RejectItem", "Item", TxtFrom.Text, TxtTo.Text, Txtlocationcode.Text, TxtCategoryCode.Text, comboBox2.Text, "", "", "", "");
                            }
                        }
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try


            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        Txtlocationcode.Text = Convert.ToString(FrmViewNew.listvar);
                        txtlocation.Text = Convert.ToString(FrmViewNew.ListSubVar);
                        txtlocation.ForeColor = Color.Black;
                        break;
                    case "Category":
                        TxtCategoryCode.Text = Convert.ToString(FrmViewNew.listvar);
                        Txtcategory.Text = Convert.ToString(FrmViewNew.ListSubVar);
                        Txtcategory.ForeColor = Color.Black;
                        break;
                    case "Item":
                        txtItemCode.Text = Convert.ToString(FrmViewNew.listvar);
                        TxtItemName.Text = Convert.ToString(FrmViewNew.ListSubVar);
                        TxtItemName.ForeColor = Color.Black;
                        break;

                }
            
             }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtlocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                        FrmV.ShowDialog();
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtlocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                FrmV.ShowDialog();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void filter()
        {
            TxtItemName.ForeColor = Color.Gray;
            TxtItemName.Text = "Press F1 For Choose";
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            Txtcategory.ForeColor = Color.Gray;
            Txtcategory.Text = "Press F1 For Choose";
            this.Txtcategory.Leave += new System.EventHandler(this.Txtcategory_Leave);
            this.Txtcategory.Enter += new System.EventHandler(this.Txtcategory_Enter);
            txtlocation.ForeColor = Color.Gray;
            txtlocation.Text = "Press F1 For Choose";
            this.txtlocation.Leave += new System.EventHandler(this.txtlocation_Leave);
            this.txtlocation.Enter += new System.EventHandler(this.txtlocation_Enter);
        }

        private void txtlocation_Enter(object sender, EventArgs e)
        {
            if (txtlocation.Text == "Press F1 For Choose")
            {
                txtlocation.Text = "";
                txtlocation.ForeColor = Color.Gray;
            }
        }

        private void txtlocation_Leave(object sender, EventArgs e)
        {
            if (txtlocation.Text.Length == 0)
            {
                txtlocation.Text = "Press F1 For Choose";
                txtlocation.ForeColor = Color.Gray;

            }
        }

        private void Txtcategory_Enter(object sender, EventArgs e)
        {
           if (Txtcategory.Text == "Press F1 For Choose")
            {
                Txtcategory.Text = "";
                Txtcategory.ForeColor = Color.Gray;
            }
        
        }

        private void Txtcategory_Leave(object sender, EventArgs e)
        {
            if (Txtcategory.Text.Length == 0)
            {
                Txtcategory.Text = "Press F1 For Choose";
                Txtcategory.ForeColor = Color.Gray;

            }
        }

        private void Txtcategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (txtlocation.Text != "Press F1 For Choose")
                        {
                            Callsearch("Category");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                            FrmV.ShowDialog();
                        }
                        else
                        {
                              MessageBox.Show("Please select the Location", SW.strCompanyName);
                
                        }

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtcategory_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (txtlocation.Text != "Press F1 For Choose")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                    FrmV.ShowDialog();
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please select the Location", SW.strCompanyName);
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (Txtcategory.Text != "Press F1 For Choose")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please select the category", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            if (TxtItemName.Text == "Press F1 For Choose")
            {
                TxtItemName.Text = "";
                TxtItemName.ForeColor = Color.Gray;
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            if (TxtItemName.Text.Length == 0)
            {
                TxtItemName.Text = "Press F1 For Choose";
                TxtItemName.ForeColor = Color.Gray;

            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (Txtcategory.Text != "Press F1 For Choose")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                            FrmV.ShowDialog();
                        }
                        else
                        {
                            MessageBox.Show("Please select the Category", SW.strCompanyName);

                        }

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (Txtcategory.Text != "Press F1 For Choose")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Scrap");
                    FrmV.ShowDialog();
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please select the Caregory", SW.strCompanyName);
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

        private void Emt()
        {
            if (TxtItemName.Text == "Press F1 For Choose")
            {
                txtItemCode.Text = "";
            }
            if (txtlocation.Text == "Press F1 For Choose")
            {
                Txtlocationcode.Text = "";
            }
            if (Txtcategory.Text == "Press F1 For Choose")
            {
                TxtCategoryCode.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtItemName.Text == "")
            {
                TxtItemName.ForeColor = Color.Gray;
                TxtItemName.Text = "Press F1 For Choose";
                this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
                this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            }
            if (txtlocation.Text == "")
            {
                txtlocation.ForeColor = Color.Gray;
                txtlocation.Text = "Press F1 For Choose";
                this.txtlocation.Leave += new System.EventHandler(this.txtlocation_Leave);
                this.txtlocation.Enter += new System.EventHandler(this.txtlocation_Enter);
            }
            if (Txtcategory.Text == "")
            {
                Txtcategory.ForeColor = Color.Gray;
                Txtcategory.Text = "Press F1 For Choose";
                this.Txtcategory.Leave += new System.EventHandler(this.Txtcategory_Leave);
                this.Txtcategory.Enter += new System.EventHandler(this.Txtcategory_Enter);
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox1.Text == "Scrap Report")
            {
                LblVendor.Visible = false;
                comboBox2.Visible = false;
               
            }
            else
            {
                LblVendor.Visible = true;
                comboBox2.Visible = true;
                
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFrom);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTo);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtTo_Validating(object sender, CancelEventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }
    }
}
