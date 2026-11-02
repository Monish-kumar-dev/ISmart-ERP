using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class frmFgCoverage : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();
        SqlConnection con;
        Double Value = 0;
        Double TQty = 0;


        public frmFgCoverage()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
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

        private void frmBOMTreeReport_Load(object sender, EventArgs e)
        {
            try
            {
                lbls2.Visible = false;
                LblHp2.Visible = false;
                lbls1.Visible = false;
                lblhelp1.Visible = false;
                lbls3.Visible = false;
                lbl3.Visible = false;

                SW.SWFormColor(this);
                  string Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                  if (Gateinward == "No")
                  {
                      ChkShortage.Visible = true;
                  }
                  else
                  {
                      ChkShortage.Visible = false;
                  }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport(string ItemCode)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                DataTable dtgroup = new DataTable();
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                DataTable dtL3 = new DataTable();
                DataTable dtL4 = new DataTable();
                DataTable dtL5 = new DataTable();
                DataTable dtL6 = new DataTable();
                DataTable dtL7 = new DataTable();

                string MainGroup = Convert.ToString(TxtMaingroup.Text);
                string SubGroup = Convert.ToString(TxtProdCategory.Text);
                String Qty = Convert.ToString(TxtQty.Text);

                FlexBomReport.AutoSizeCols();

                dtgroup = BL.SelectFGCOVERAGE(MainGroup, SubGroup, "", "Category","");
                //if (TxtProdCode.Text == "")
                //{
                    //FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    //FlexBomReport.Rows = 3;
                    //FlexBomReport.FixedRows = 3;
                    //FlexBomReport.Cols = 7;

                    //int maxrow = 0;

                    //if (dtgroup.Rows.Count > 0)
                    //{
                    //    for (int s = 0; s < dtgroup.Rows.Count; s++)
                    //    {
                    //        dt = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtgroup.Rows[s]["ItemCode"].ToString(), "BOM");
                    //        if (dt.Rows.Count > 0)
                    //        {
                    //            if (s == 0)
                    //            {
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, dtgroup.Rows[s]["ItemCode"].ToString() + " | " + dtgroup.Rows[s]["ItemName"].ToString() + " | " + dtgroup.Rows[s]["CustomerPartNo"].ToString());
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, FlexBomReport.Cols - 1, true);
                    //                FlexBomReport.set_MergeRow(0, true);
                    //                FlexBomReport.set_MergeRow(1, true);
                    //            }
                    //            else
                    //            {
                    //                FlexBomReport.Rows += 1;
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
                    //                FlexBomReport.Rows += 1;
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, dtgroup.Rows[s]["ItemCode"].ToString() + " | " + dtgroup.Rows[s]["ItemName"].ToString() + " | " + dtgroup.Rows[s]["CustomerPartNo"].ToString());
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexBomReport.Rows - 2, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexBomReport.Rows - 2, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                    //                FlexBomReport.set_MergeRow(FlexBomReport.Rows - 1, true);
                    //                FlexBomReport.set_MergeRow(FlexBomReport.Rows - 2, true);
                    //                FlexBomReport.Rows += 1;
                    //                FlexBomReport.set_MergeRow(FlexBomReport.Rows - 1, true);
                    //                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 3, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Lavender);
                    //            }
                    //            FlexBomReport[FlexBomReport.Rows - 1, 0] = "LEVEL";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 1] = "ITEM CODE";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 2] = "CUSTOMER PARTNO";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 3] = "ITEM NAME";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 4] = "NORMS";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 5] = "REQUIRED QUANTITY";
                    //            FlexBomReport[FlexBomReport.Rows - 1, 6] = "STOCK QUANTITY";

                    //            for (int i = 0; i < dt.Rows.Count; i++)
                    //            {
                    //                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                    //                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
                    //                FlexBomReport[FlexBomReport.Rows - 1, 0] = "I";
                    //                FlexBomReport[FlexBomReport.Rows - 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                    //                FlexBomReport[FlexBomReport.Rows - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    //                FlexBomReport[FlexBomReport.Rows - 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                    //                FlexBomReport[FlexBomReport.Rows - 1, 4] = dt.Rows[i]["Quantity"].ToString();
                    //                FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                FlexBomReport[FlexBomReport.Rows - 1, 6] = dt.Rows[i]["StockQty"].ToString();

                    //                //*** Level Two ***//
                    //                dtL1 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dt.Rows[i]["MaterialCode"].ToString(), "BOM");
                    //                if (dtL1.Rows.Count > 0)
                    //                {
                    //                    for (int j = 0; j < dtL1.Rows.Count; j++)
                    //                    {
                    //                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "II";
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "   " + dtL1.Rows[j]["MaterialCode"].ToString();
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "   " + dtL1.Rows[j]["ItemName"].ToString();
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "   " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL1.Rows[j]["Quantity"].ToString();
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                        FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL1.Rows[j]["StockQty"].ToString();

                    //                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);

                    //                        //*** Level Three ***//
                    //                        dtL2 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL1.Rows[j]["MaterialCode"].ToString(), "BOM");
                    //                        if (dtL2.Rows.Count > 0)
                    //                        {
                    //                            for (int k = 0; k < dtL2.Rows.Count; k++)
                    //                            {
                    //                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "III";
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "       " + dtL2.Rows[k]["MaterialCode"].ToString();
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "       " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "       " + dtL2.Rows[k]["ItemName"].ToString();
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL2.Rows[k]["Quantity"].ToString();
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL2.Rows[k]["StockQty"].ToString();

                    //                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkMagenta);

                    //                                //*** Level Four ***//
                    //                                dtL3 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL2.Rows[k]["MaterialCode"].ToString(), "BOM");
                    //                                if (dtL3.Rows.Count > 0)
                    //                                {
                    //                                    for (int l = 0; l < dtL3.Rows.Count; l++)
                    //                                    {
                    //                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "IV";
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "         " + dtL3.Rows[l]["MaterialCode"].ToString();
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "         " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "         " + dtL3.Rows[l]["ItemName"].ToString();
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL3.Rows[l]["Quantity"].ToString();
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL3.Rows[l]["StockQty"].ToString();

                    //                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkGreen);

                    //                                        //*** Level Five ***//
                    //                                        dtL4 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL3.Rows[l]["MaterialCode"].ToString(), "BOM");
                    //                                        if (dtL4.Rows.Count > 0)
                    //                                        {
                    //                                            for (int m = 0; m < dtL4.Rows.Count; m++)
                    //                                            {
                    //                                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "V";
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "           " + dtL4.Rows[m]["MaterialCode"].ToString();
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "           " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "           " + dtL4.Rows[m]["ItemName"].ToString();
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL4.Rows[m]["Quantity"].ToString();
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL4.Rows[m]["StockQty"].ToString();

                    //                                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Crimson);

                    //                                                //*** Level Six ***//
                    //                                                dtL5 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL4.Rows[m]["MaterialCode"].ToString(), "BOM");
                    //                                                if (dtL5.Rows.Count > 0)
                    //                                                {
                    //                                                    for (int n = 0; n < dtL5.Rows.Count; n++)
                    //                                                    {
                    //                                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "VI";
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "             " + dtL5.Rows[n]["MaterialCode"].ToString();
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "             " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "             " + dtL5.Rows[n]["ItemName"].ToString();
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL5.Rows[n]["Quantity"].ToString();
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL5.Rows[n]["StockQty"].ToString();

                    //                                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOliveGreen);

                    //                                                        //*** Level Seven ***//
                    //                                                        dtL6 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL5.Rows[n]["MaterialCode"].ToString(), "BOM");
                    //                                                        if (dtL6.Rows.Count > 0)
                    //                                                        {
                    //                                                            for (int o = 0; o < dtL6.Rows.Count; o++)
                    //                                                            {
                    //                                                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "VII";
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "               " + dtL6.Rows[o]["MaterialCode"].ToString();
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "               " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "               " + dtL6.Rows[o]["ItemName"].ToString();
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL6.Rows[o]["Quantity"].ToString();
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL6.Rows[o]["StockQty"].ToString();


                    //                                                                //*** Level Eight ***//
                    //                                                                dtL7 = BL.SelectFGCOVERAGE(MainGroup, SubGroup, dtL6.Rows[o]["MaterialCode"].ToString(), "BOM");
                    //                                                                if (dtL7.Rows.Count > 0)
                    //                                                                {
                    //                                                                    for (int p = 0; p < dtL7.Rows.Count; p++)
                    //                                                                    {
                    //                                                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                    //                                                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "VIII";
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "                 " + dtL7.Rows[p]["MaterialCode"].ToString();
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "                 " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "                 " + dtL7.Rows[p]["ItemName"].ToString();
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL7.Rows[p]["Quantity"].ToString();
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 5] = (Convert.ToDouble(dtL6.Rows[p]["Quantity"].ToString()) * Convert.ToDouble(Qty));
                    //                                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL7.Rows[p]["StockQty"].ToString();

                    //                                                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkTurquoise);
                    //                                                                    }
                    //                                                                }
                    //                                                            }
                    //                                                        }
                    //                                                    }
                    //                                                }
                    //                                            }
                    //                                        }
                    //                                    }
                    //                                }
                    //                            }
                    //                        }
                    //                    }
                    //                }
                    //            }

                    //            FlexBomReport.set_ColWidth(0, 50);
                    //            FlexBomReport.set_ColWidth(1, 160);
                    //            FlexBomReport.set_ColWidth(2, 150);
                    //            FlexBomReport.set_ColWidth(3, 250);
                    //            FlexBomReport.set_ColWidth(4, 70);
                    //            FlexBomReport.set_ColWidth(6, 160);
                    //            FlexBomReport.set_ColWidth(7, 250);
                    //            //FlexBomReport.Refresh();                                
                    //        }
                    //        //maxrow = dt.Rows.Count + dtL1.Rows.Count + dtL2.Rows.Count + dtL3.Rows.Count + dtL4.Rows.Count + dtL5.Rows.Count + dtL6.Rows.Count + dtL7.Rows.Count;
                    //        maxrow = 14;
                    //    }
                    //}
                //}
                //else
                //{
                    if (TxtProdCode.Text != "")
                    {
                        if (TxtQty.Text != "")
                        {
                            dt = BL.SelectFGCOVERAGE("", "", ItemCode, "BOM", TxtQty.Text);
                            if (dt.Rows.Count > 0)
                            {

                                FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                FlexBomReport.Rows = 0;
                                FlexBomReport.Rows = 3;
                                FlexBomReport.FixedRows = 3;
                                FlexBomReport.Cols = 8;

                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "FG COVERAGE");
                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, TxtProdCode.Text + " | " + TxtProdName.Text);
                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, FlexBomReport.Cols - 1, true);
                                FlexBomReport.set_MergeRow(0, true);
                                FlexBomReport.set_MergeRow(1, true);
                                FlexBomReport.AutoSizeCols();

                                FlexBomReport[2, 0] = "LEVEL";
                                FlexBomReport[2, 1] = "ITEM CODE";
                                FlexBomReport[2, 2] = "CUSTOMER PARTNO";
                                FlexBomReport[2, 3] = "ITEM NAME";
                                FlexBomReport[2, 4] = "NORMS";
                                FlexBomReport[2, 5] = "REQUIRED QUANTITY";
                                FlexBomReport[2, 6] = "STOCK QUANTITY";
                                FlexBomReport[2, 7] = "UOM";

                                FlexBomReport.set_ColWidth(0, 100);
                                FlexBomReport.set_ColWidth(1, 150);
                                FlexBomReport.set_ColWidth(2, 150);
                                FlexBomReport.set_ColWidth(3, 600);
                                FlexBomReport.set_ColWidth(4, 100);
                                FlexBomReport.set_ColWidth(5, 200);
                                FlexBomReport.set_ColWidth(6, 200);
                                FlexBomReport.set_ColWidth(7, 150);



                                //*** Level One ***//
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                    //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "I";
                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()), 6);

                                   
                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                    Double Itemstock = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dt.Rows[i]["MaterialCode"].ToString()));
                                    if (Itemstock>0)
                                    {
                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock;
                                    }
                                    else
                                    {
                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                                    }
                                   
                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dt.Rows[i]["UOM"].ToString();

                                    //*** Level Two ***//
                                    dtL1 = BL.SelectFGCOVERAGE("", "", dt.Rows[i]["MaterialCode"].ToString(), "BOM","");
                                    if (dtL1.Rows.Count > 0)
                                    {
                                        //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                        //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                        for (int j = 0; j < dtL1.Rows.Count; j++)
                                        {


                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                            //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 1);
                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "II";
                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "   " + dtL1.Rows[j]["MaterialCode"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "   " + dtL1.Rows[j]["ItemName"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "   " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()), 6);
                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                            Double Itemstock1 = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString()));
                                            if (Itemstock1 > 0)
                                            {
                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock1;
                                            }
                                            else
                                            {
                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                            }
                                           // FlexBomReport[FlexBomReport.Rows - 1, 6] = 
                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL1.Rows[j]["UOM"].ToString();

                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);

                                            //*** Level Three ***//
                                            dtL2 = BL.SelectFGCOVERAGE("", "", dtL1.Rows[j]["MaterialCode"].ToString(), "BOM","");
                                            if (dtL2.Rows.Count > 0)
                                            {
                                                //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                for (int k = 0; k < dtL2.Rows.Count; k++)
                                                {

                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "III";
                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "       " + dtL2.Rows[k]["MaterialCode"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "       " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "       " + dtL2.Rows[k]["ItemName"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString()), 6);
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);

                                                    Double Itemstock2 = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString()));
                                                    if (Itemstock2 > 0)
                                                    {
                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock2;
                                                    }
                                                    else
                                                    {
                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                    }
                                                   // FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL2.Rows[k]["UOM"].ToString();

                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkMagenta);

                                                    //*** Level Four ***//
                                                    dtL3 = BL.SelectFGCOVERAGE("", "", dtL2.Rows[k]["MaterialCode"].ToString(), "BOM","");
                                                    if (dtL3.Rows.Count > 0)
                                                    {
                                                        FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                        for (int l = 0; l < dtL3.Rows.Count; l++)
                                                        {

                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "IV";
                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "         " + dtL3.Rows[l]["MaterialCode"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "         " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "         " + dtL3.Rows[l]["ItemName"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString()), 6);
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL3.Rows[l]["UOM"].ToString();

                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkGreen);

                                                            //*** Level Five ***//
                                                            dtL4 = BL.SelectFGCOVERAGE("", "", dtL3.Rows[l]["MaterialCode"].ToString(), "BOM","");
                                                            if (dtL4.Rows.Count > 0)
                                                            {
                                                                FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                for (int m = 0; m < dtL4.Rows.Count; m++)
                                                                {

                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "V";
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "           " + dtL4.Rows[m]["MaterialCode"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "           " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "           " + dtL4.Rows[m]["ItemName"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()), 6);
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL4.Rows[m]["UOM"].ToString();
                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Crimson);

                                                                    //*** Level Six ***//
                                                                    dtL5 = BL.SelectFGCOVERAGE("", "", dtL4.Rows[m]["MaterialCode"].ToString(), "BOM","");
                                                                    if (dtL5.Rows.Count > 0)
                                                                    {
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                        for (int n = 0; n < dtL5.Rows.Count; n++)
                                                                        {

                                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "VI";
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "             " + dtL5.Rows[n]["MaterialCode"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "             " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "             " + dtL5.Rows[n]["ItemName"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString()), 6);
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL5.Rows[n]["UOM"].ToString();
                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOliveGreen);

                                                                            //*** Level Seven ***//
                                                                            dtL6 = BL.SelectFGCOVERAGE("", "", dtL5.Rows[n]["MaterialCode"].ToString(), "BOM","");
                                                                            if (dtL6.Rows.Count > 0)
                                                                            {
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                                for (int o = 0; o < dtL6.Rows.Count; o++)
                                                                                {

                                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "VII";
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "               " + dtL6.Rows[o]["MaterialCode"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "               " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "               " + dtL6.Rows[o]["ItemName"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString()), 6);
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL6.Rows[o]["UOM"].ToString();
                                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOrange);

                                                                                    //*** Level Eight ***//
                                                                                    dtL7 = BL.SelectFGCOVERAGE("", "", dtL6.Rows[o]["MaterialCode"].ToString(), "BOM","");
                                                                                    if (dtL7.Rows.Count > 0)
                                                                                    {
                                                                                        //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                                        //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                                        for (int p = 0; p < dtL7.Rows.Count; p++)
                                                                                        {

                                                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "VIII";
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "                 " + dtL7.Rows[p]["MaterialCode"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "                 " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "                 " + dtL7.Rows[p]["ItemName"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL7.Rows[p]["Quantity"].ToString()), 6);
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL7.Rows[p]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL7.Rows[p]["UOM"].ToString();
                                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkTurquoise);

                                                                                        }
                                                                                    }
                                                                                }
                                                                            }

                                                                        }
                                                                    }

                                                                }
                                                            }

                                                        }
                                                    }

                                                }
                                            }



                                        }
                                    }
                                }
                            }




                            //FlexBomReport.set_ColWidth(0, 50);
                            //FlexBomReport.set_ColWidth(1, 160);
                            //FlexBomReport.set_ColWidth(2, 150);
                            //FlexBomReport.set_ColWidth(3, 250);
                            //FlexBomReport.set_ColWidth(4, 70);
                            //FlexBomReport.set_ColWidth(6, 160);
                            //FlexBomReport.set_ColWidth(7, 250);
                            FlexBomReport.Refresh();
                        }
                        else
                        {
                            MessageBox.Show("Quantity Should Not Be Empty");
                        }
                    }
                    else
                    {
                        MessageBox.Show("PartCode Should Not Be Empty");
                    }
                
            //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        public void LoadReportArrow(string ItemCode)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                DataTable dtgroup = new DataTable();
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                DataTable dtL3 = new DataTable();
                DataTable dtL4 = new DataTable();
                DataTable dtL5 = new DataTable();
                DataTable dtL6 = new DataTable();
                DataTable dtL7 = new DataTable();

                 Value = 0;
                 TQty = 0;

                string MainGroup = Convert.ToString(TxtMaingroup.Text);
                string SubGroup = Convert.ToString(TxtProdCategory.Text);
                String Qty = Convert.ToString(TxtQty.Text);

                FlexBomReport.AutoSizeCols();
                DataTable DTRate = new DataTable();
                String Cost = "";
                dtgroup = BL.SelectFGCOVERAGE(MainGroup, SubGroup, "", "Category","");
                
                if (TxtProdCode.Text != "")
                {
                    
                        dt = BL.SelectFGCOVERAGE("", "", ItemCode, "BOMArrow","");
                        if (dt.Rows.Count > 0)
                        {

                            FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            FlexBomReport.Rows = 0;
                            FlexBomReport.Rows = 3;
                            FlexBomReport.FixedRows = 3;
                            FlexBomReport.Cols = 9;

                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "FG COVERAGE");
                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, TxtProdCode.Text + " | " + TxtProdName.Text);
                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, FlexBomReport.Cols - 1, true);
                            FlexBomReport.set_MergeRow(0, true);
                            FlexBomReport.set_MergeRow(1, true);
                            FlexBomReport.AutoSizeCols();

                            FlexBomReport[2, 0] = "LEVEL";
                            FlexBomReport[2, 1] = "ITEM CODE";
                            FlexBomReport[2, 2] = "CUSTOMER PARTNO";
                            FlexBomReport[2, 3] = "ITEM NAME";
                            FlexBomReport[2, 4] = "NORMS";
                            FlexBomReport[2, 5] = "REQUIRED QUANTITY";
                            FlexBomReport[2, 6] = "STOCK QUANTITY";
                            FlexBomReport[2, 7] = "VALUE";
                            FlexBomReport[2, 8] = "UOM";

                            FlexBomReport.set_ColWidth(0, 100);
                            FlexBomReport.set_ColWidth(1, 150);
                            FlexBomReport.set_ColWidth(2, 150);
                            FlexBomReport.set_ColWidth(3, 600);
                            FlexBomReport.set_ColWidth(4, 100);
                            FlexBomReport.set_ColWidth(5, 200);
                            FlexBomReport.set_ColWidth(6, 200);
                            FlexBomReport.set_ColWidth(7, 200);
                            FlexBomReport.set_ColWidth(8, 150);

                           

                            //*** Level One ***//
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "I";
                                FlexBomReport[FlexBomReport.Rows - 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                                FlexBomReport[FlexBomReport.Rows - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                                FlexBomReport[FlexBomReport.Rows - 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                                FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()), 6);

                                if (TxtQty.Text != "")
                                {
                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                }
                                else
                                {
                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round(Convert.ToDouble(dt.Rows[i]["Quantity"].ToString()), 6);
                                }
                                Double Itemstock = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails","ItemCode", dt.Rows[i]["MaterialCode"].ToString()));
                                if (Itemstock > 0)
                                {
                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock;
                                }
                                else
                                {
                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                                }
                                if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                {
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                }                                                                                                                                               

                                DTRate =  BL.SelectFGCOVERAGE("", "", dt.Rows[i]["MaterialCode"].ToString(), "Rate","");
                                if (DTRate.Rows.Count > 0)
                                {
                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                }
                                else
                                {
                                     Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MaterialCode"].ToString());
                                     if (Cost != "")
                                     {
                                         FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                     }
                                }
                                TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);

                                FlexBomReport[FlexBomReport.Rows - 1, 8] = dt.Rows[i]["UOM"].ToString();

                                //*** Level Two ***//
                                dtL1 = BL.SelectFGCOVERAGE("", "", dt.Rows[i]["MaterialCode"].ToString(), "BOMArrow","");
                                if (dtL1.Rows.Count > 0)
                                {
                                    //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                    //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                    for (int j = 0; j < dtL1.Rows.Count; j++)
                                    {


                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                        //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 1);
                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "II";
                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "   " + dtL1.Rows[j]["MaterialCode"].ToString();
                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "   " + dtL1.Rows[j]["ItemName"].ToString();
                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "   " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()), 6);
                                        if (TxtQty.Text != "")
                                        {
                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                        }
                                        else
                                        {
                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round(Convert.ToDouble(dtL1.Rows[j]["Quantity"].ToString()), 6);
                                        }
                                        Double Itemstock1 = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString()));
                                        if (Itemstock1 > 0)
                                        {
                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock1;
                                        }
                                        else
                                        {
                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                        }
                                        if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                        {
                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                        } 
                                        DTRate =  BL.SelectFGCOVERAGE("", "", dtL1.Rows[j]["MaterialCode"].ToString(), "Rate","");
                                        if (DTRate.Rows.Count > 0)
                                        {
                                            FlexBomReport[FlexBomReport.Rows - 1, 7] =  Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                        }
                                        else
                                        {
                                            Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                            if (Cost != "")
                                            {
                                                FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                            }
                                        }
                                        TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                        Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                        // FlexBomReport[FlexBomReport.Rows - 1, 6] = 
                                        FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL1.Rows[j]["UOM"].ToString();

                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);

                                        //*** Level Three ***//
                                        dtL2 = BL.SelectFGCOVERAGE("", "", dtL1.Rows[j]["MaterialCode"].ToString(), "BOMArrow","");
                                        if (dtL2.Rows.Count > 0)
                                        {
                                            //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                            //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                            for (int k = 0; k < dtL2.Rows.Count; k++)
                                            {

                                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "III";
                                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "       " + dtL2.Rows[k]["MaterialCode"].ToString();
                                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "       " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "       " + dtL2.Rows[k]["ItemName"].ToString();
                                                FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString()), 6);
                                                if (TxtQty.Text != "")
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                }
                                                else
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL2.Rows[k]["Quantity"].ToString())), 6);
                                                }
                                                Double Itemstock2 = Convert.ToDouble(SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString()));
                                                if (Itemstock2 > 0)
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = Itemstock2;
                                                }
                                                else
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", " Tbl_partstock", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                }
                                                if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                {
                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                } 

                                                DTRate = BL.SelectFGCOVERAGE("", "", dtL2.Rows[k]["MaterialCode"].ToString(), "Rate","");
                                                if (DTRate.Rows.Count > 0)
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] =  Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                }
                                                else
                                                {
                                                    Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                    if (Cost != "")
                                                    {
                                                        FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                    }
                                                }
                                                TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                                // FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "Tbl_ItemStock", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL2.Rows[k]["UOM"].ToString();

                                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkMagenta);

                                                //*** Level Four ***//
                                                dtL3 = BL.SelectFGCOVERAGE("", "", dtL2.Rows[k]["MaterialCode"].ToString(), "BOMArrow","");
                                                if (dtL3.Rows.Count > 0)
                                                {
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                    for (int l = 0; l < dtL3.Rows.Count; l++)
                                                    {

                                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "IV";
                                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "         " + dtL3.Rows[l]["MaterialCode"].ToString();
                                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "         " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "         " + dtL3.Rows[l]["ItemName"].ToString();
                                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString()), 6);
                                                        if (TxtQty.Text != "")
                                                        {
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                        }
                                                        else
                                                        {
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL3.Rows[l]["Quantity"].ToString())), 6);
                                                        }
                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                        if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                        {
                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                        } 
                                                        
                                                        DTRate = BL.SelectFGCOVERAGE("", "", dtL3.Rows[l]["MaterialCode"].ToString(), "Rate","");
                                                        if (DTRate.Rows.Count > 0)
                                                        {
                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] =  Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                        }
                                                        else
                                                        {
                                                            Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                            if (Cost != "")
                                                            {
                                                                FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                            }
                                                        }
                                                        TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                        Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                                        FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL3.Rows[l]["UOM"].ToString();

                                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkGreen);

                                                        //*** Level Five ***//
                                                        dtL4 = BL.SelectFGCOVERAGE("", "", dtL3.Rows[l]["MaterialCode"].ToString(), "BOMArrow","");
                                                        if (dtL4.Rows.Count > 0)
                                                        {
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                            for (int m = 0; m < dtL4.Rows.Count; m++)
                                                            {

                                                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "V";
                                                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "           " + dtL4.Rows[m]["MaterialCode"].ToString();
                                                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "           " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "           " + dtL4.Rows[m]["ItemName"].ToString();
                                                                FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()), 6);
                                                                if (TxtQty.Text != "")
                                                                {
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                }
                                                                else
                                                                {
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL4.Rows[m]["Quantity"].ToString()) ), 6);
                                                                }
                                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());

                                                                if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                                {
                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                                } 
                                                                DTRate =  BL.SelectFGCOVERAGE("", "", dtL4.Rows[m]["MaterialCode"].ToString(), "Rate","");
                                                                if (DTRate.Rows.Count > 0)
                                                                {
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                                }
                                                                else
                                                                {
                                                                    Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                                    if (Cost != "")
                                                                    {
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                                    }
                                                                }
                                                                TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                                Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                                                FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL4.Rows[m]["UOM"].ToString();
                                                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Crimson);

                                                                //*** Level Six ***//
                                                                dtL5 = BL.SelectFGCOVERAGE("", "", dtL4.Rows[m]["MaterialCode"].ToString(), "BOMArrow","");
                                                                if (dtL5.Rows.Count > 0)
                                                                {
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                    for (int n = 0; n < dtL5.Rows.Count; n++)
                                                                    {

                                                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "VI";
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "             " + dtL5.Rows[n]["MaterialCode"].ToString();
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "             " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "             " + dtL5.Rows[n]["ItemName"].ToString();
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString()), 6);
                                                                        if (TxtQty.Text != "")
                                                                        {
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                        }
                                                                        else
                                                                        {
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL5.Rows[n]["Quantity"].ToString())), 6);
                                                                        }
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                        if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                                        {
                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                                        } 
                                                                        DTRate =  BL.SelectFGCOVERAGE("", "", dtL5.Rows[n]["MaterialCode"].ToString(), "Rate","");
                                                                        if (DTRate.Rows.Count > 0)
                                                                        {
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] =  Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                                        }
                                                                        else
                                                                        {
                                                                            Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                            if (Cost != "")
                                                                            {
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                                            }
                                                                        }
                                                                        TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                                        Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                                                        FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL5.Rows[n]["UOM"].ToString();
                                                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOliveGreen);

                                                                        //*** Level Seven ***//
                                                                        dtL6 = BL.SelectFGCOVERAGE("", "", dtL5.Rows[n]["MaterialCode"].ToString(), "BOMArrow","");
                                                                        if (dtL6.Rows.Count > 0)
                                                                        {
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                            for (int o = 0; o < dtL6.Rows.Count; o++)
                                                                            {

                                                                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "VII";
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "               " + dtL6.Rows[o]["MaterialCode"].ToString();
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "               " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "               " + dtL6.Rows[o]["ItemName"].ToString();
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString()), 6);
                                                                                if (TxtQty.Text != "")
                                                                                {
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                                }
                                                                                else
                                                                                {
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL6.Rows[o]["Quantity"].ToString())), 6);
                                                                                }
                                                                                FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                                                {
                                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                                                } 
                                                                                DTRate= BL.SelectFGCOVERAGE("", "", dtL6.Rows[o]["MaterialCode"].ToString(), "Rate","");
                                                                                if (DTRate.Rows.Count > 0)
                                                                                {
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] =  Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                                                }
                                                                                else
                                                                                {
                                                                                    Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                    if (Cost != "")
                                                                                    {
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                                                    }
                                                                                }
                                                                                TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                                                Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);

                                                                                FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL6.Rows[o]["UOM"].ToString();
                                                                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOrange);

                                                                                //*** Level Eight ***//
                                                                                dtL7 = BL.SelectFGCOVERAGE("", "", dtL6.Rows[o]["MaterialCode"].ToString(), "BOMArrow","");
                                                                                if (dtL7.Rows.Count > 0)
                                                                                {
                                                                                    //FlexBomReport[FlexBomReport.Rows - 1, 5] = "0";
                                                                                    //FlexBomReport[FlexBomReport.Rows - 1, 6] = "0";
                                                                                    for (int p = 0; p < dtL7.Rows.Count; p++)
                                                                                    {

                                                                                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                        //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 0] = "VIII";
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 1] = "                 " + dtL7.Rows[p]["MaterialCode"].ToString();
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 2] = "                 " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 3] = "                 " + dtL7.Rows[p]["ItemName"].ToString();
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 4] = Math.Round(Convert.ToDouble(dtL7.Rows[p]["Quantity"].ToString()), 6);
                                                                                        if (TxtQty.Text != "")
                                                                                        {
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL7.Rows[p]["Quantity"].ToString()) * Convert.ToDouble(Qty)), 6);
                                                                                        }
                                                                                        else
                                                                                        {
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = Math.Round((Convert.ToDouble(dtL7.Rows[p]["Quantity"].ToString())), 6);
                                                                                        }
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 6] = SW.SWGet_SumQty("Quantity", "ViwOperationWiseStockDetails", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                        if (Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 5]) > Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]))
                                                                                        {
                                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Tomato);
                                                                                        } 
                                                                                        DTRate = BL.SelectFGCOVERAGE("", "", dtL7.Rows[p]["MaterialCode"].ToString(), "Rate","");
                                                                                        if (DTRate.Rows.Count > 0)
                                                                                        {
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(DTRate.Rows[0]["Rate"]);
                                                                                        }
                                                                                        else
                                                                                        {
                                                                                            Cost = SW.SWGet_Name("Cost", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                            if (Cost != "")
                                                                                            {
                                                                                                FlexBomReport[FlexBomReport.Rows - 1, 7] = Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]) * Convert.ToDouble(Cost);
                                                                                            }
                                                                                        }

                                                                                        TQty += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 6]);
                                                                                        Value += Convert.ToDouble(FlexBomReport[FlexBomReport.Rows - 1, 7]);
                                                                                        FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL7.Rows[p]["UOM"].ToString();
                                                                                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkTurquoise);

                                                                                    }
                                                                                }
                                                                            }
                                                                        }

                                                                    }
                                                                }

                                                            }
                                                        }

                                                    }
                                                }

                                            }
                                        }



                                    }
                                }
                            }
                        }




                        //FlexBomReport.set_ColWidth(0, 50);
                        //FlexBomReport.set_ColWidth(1, 160);
                        //FlexBomReport.set_ColWidth(2, 150);
                        //FlexBomReport.set_ColWidth(3, 250);
                        //FlexBomReport.set_ColWidth(4, 70);
                        //FlexBomReport.set_ColWidth(6, 160);
                        //FlexBomReport.set_ColWidth(7, 250);
                        if (ChkShortage.Checked == true)
                        {
                            Value = 0;
                            TQty = 0;
                            for (int i = 3; i < FlexBomReport.Rows; i++)
                            {
                                CellRange rg = FlexBomReport.GetCellRange(i, 0, i, FlexBomReport.Cols - 1);
                                if (rg.StyleNew.BackColor != Color.Tomato)
                                {
                                    FlexBomReport.set_RowHidden(i, true);
                                }
                                else
                                {
                                    Value += Convert.ToDouble(FlexBomReport[i, 6]);
                                    TQty += Convert.ToDouble(FlexBomReport[i, 7]);
                                }

                            }
                        }
                        FlexBomReport.Rows += 1;
                        FlexBomReport[FlexBomReport.Rows - 1, 6] = TQty;
                        FlexBomReport[FlexBomReport.Rows - 1, 7] = Math.Round(Value,2);
                        FlexBomReport.Refresh();
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Quantity Should Not Be Empty");
                    //}
                }
                else
                {
                    MessageBox.Show("PartCode Should Not Be Empty");
                }

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void frmBOMTreeReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmBOMTreeReport_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {           
                case "MainGroup":
                    //SW.SWComSearch("select distinct MainGroupCode,MainGroupName from tbl_maingroup Where MainGroupCode in (Select MainGroup from Tbl_BomHd)", "MainGroup", "MainGroupCode", "MainGroupName", this, "where", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct MainGroupCode,MainGroupName from tbl_maingroup", "MainGroup", "MainGroupCode", "MainGroupName", this, "", "Main Group Code", "Main Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ProdCategory":
                    SW.SWComSearch("select distinct SubGroupCode,SubGroupName from Tbl_ItemSubGroup where MainGroupCode='" + TxtMainGroupCode.Text + "'", "ProdCategory", "SubGroupCode", "SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Product":
                    if (TxtMainGroupCode.Text != "" && TxtProdCategoryCode.Text != "")
                    {
                        SW.SWComSearch("select distinct a.ItemCode,b.CustomerPartNo,a.ItemName,a.UOM,a.Model from ViwItem a,Tbl_ItemHd  B   Where  a.ItemCode=b.ItemCode and  a.MainGroup = '" + TxtMainGroupCode.Text + "' and a.SubGroup = '" + TxtProdCategoryCode.Text + "' and a.ItemCode in (Select partCode from Tbl_BomHd)", "Product", "a.ItemCode", "b.CustomerPartNo", this, "where", "Product Code", "Customer PartNo ", "Desc", "a.ItemName", "Product Name", "a.UOM", "UOM", "a.Model", "Model", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct a.ItemCode,b.CustomerPartNo,a.ItemName,a.UOM,a.Model from ViwItem a,Tbl_ItemHd  B Where  a.ItemCode=b.ItemCode and a.ItemCode in (Select partCode from Tbl_BomHd) and b.Category in('Sub Assembly', 'Finished Goods')", "Product", "a.ItemCode", "b.CustomerPartNo", this, "where", "Product Code", "Customer PartNo ", "Desc", "a.ItemName", "Product Name", "a.UOM", "UOM", "a.Model", "Model", "", "", "", "", "", 0, "");
                    }
                    break;                                   
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                
                case "MainGroup":
                    TxtMainGroupCode.Text = FrmView.listvar;
                    TxtMaingroup.Text = FrmView.ListSubVar;
                    TxtProdCategoryCode.Clear();
                    TxtProdCategory.Clear();
                    TxtProdCategory.Focus();
                    FlexBomReport.Rows = 0;
                    FlexBomReport.Rows = 1;
                    FlexBomReport.Cols = 1;
                    FlexBomReport.FixedRows = 1;
                    break;
                case "ProdCategory":
                    TxtProdCategoryCode   .Text = FrmView.listvar;
                    TxtProdCategory.Text = FrmView.ListSubVar;
                    TxtProdCode.Clear();
                    TxtProdName.Clear();
                    TxtProdCode.Focus();
                    break;
                case "Product":
                    TxtProdCode.Text = FrmView.listvar;
                    TxtProdName.Text = FrmView.ListSubVar;
                    BtnSubmit.Focus();
                    break;                                   
            }
        }

        private void TxtProdCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProdCategory");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
                }
                e.Handled = true;
                TxtProdCategoryCode.Clear();
                TxtProdCategory.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProdCategory");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                        FrmV.ShowDialog(this);
                        //CodeGen();
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        TxtProdCategory.Clear();
                        TxtProdCategoryCode.Clear();
                       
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

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Product");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Product");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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

        private void TxtMainGroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MainGroup");
                           SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                            FrmV.Show(this);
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

        private void TxtMainGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainGroup");
                       SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                        FrmV.Show(this);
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            LoadReport(TxtProdCode.Text);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
           
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
          
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
           
        }

        private void TxtMaingroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaingroup_Enter(object sender, EventArgs e)
        {
            lbls1.Visible = true;
            lblhelp1.Visible = true;
        }

        private void TxtMaingroup_Leave(object sender, EventArgs e)
        {
            lbls1.Visible = false;
            lblhelp1.Visible = false;
        }

        private void TxtProdCategory_Enter(object sender, EventArgs e)
        {
            lbls2.Visible = true;
            LblHp2.Visible = true;

        }

        private void TxtProdCategory_Leave(object sender, EventArgs e)
        {
            lbls2.Visible = false;
            LblHp2.Visible = false;
        }

        private void TxtProdCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ProdCategory");
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Product");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FgCoverage");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_Enter(object sender, EventArgs e)
        {
            lbls3.Visible = true;
            lbl3.Visible = true;
        }

        private void TxtProdCode_Leave(object sender, EventArgs e)
        {
            lbls3.Visible = false;
            lbl3.Visible = false;
        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
        {
            string Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
            if (Gateinward == "No")
            {
                LoadReportArrow(TxtProdCode.Text);
              
            }
            else
            {
                LoadReport(TxtProdCode.Text);
            }
           
        }

        private void BtnExcelExport_Click_1(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexBomReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlexBomReport.Rows = 0;
                    FlexBomReport.Rows = 1;
                    FlexBomReport.Cols = 1;
                    FlexBomReport.FixedRows = 1;
                    StrAction = "Save";
                    TxtProdCategory.Focus();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void _btnPrint_Click_1(object sender, EventArgs e)
        {
            PrintDocument pd = FlexBomReport.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexBomReport.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void GrpOptions_Enter(object sender, EventArgs e)
        {

        }

        private void FlexBomReport_Click(object sender, EventArgs e)
        {
           
        }

        private void FlexBomReport_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlexBomReport.ColSel == 6)
            {
                int Row = FlexBomReport.Row;
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectFGCOVERAGE("", "", Convert.ToString(FlexBomReport[Row, 1]), "ShowPopUP","");
                    Flxpopup.DataSource = null;
                    if (dt.Rows.Count > 0)
                    {
                        Flxpopup.DataSource = dt;
                        Flxpopup.AutoSizeCols();
                        pnlDetails.Visible = true;
                    }
                    else
                    {
                        pnlDetails.Visible = false;
                    }
                    SW.SWRowHeaderNocomp(Flxpopup);
                    
                }
                else if ((int)e.KeyCode == (int)Keys.Back)
                {
                    pnlDetails.Visible = false;
                }
            }
        }
        private void PopUP(String ItemCode)
        {

        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            pnlDetails.Visible = false;
        }

        private void ChkShortage_CheckedChanged(object sender, EventArgs e)
        {
            ChkShortagedetail();
        }
        private void ChkShortagedetail()
        {
            if (ChkShortage.Checked == true)
            {
                Value = 0;
                TQty = 0;
                for (int i = 3; i < FlexBomReport.Rows; i++)
                {
                    CellRange rg = FlexBomReport.GetCellRange(i, 0, i, FlexBomReport.Cols - 1);
                    if (rg.StyleNew.BackColor != Color.Tomato)
                    {
                        FlexBomReport.set_RowHidden(i, true);

                    }
                    else
                    {
                        TQty += Convert.ToDouble(FlexBomReport[i, 6]);
                        Value += Convert.ToDouble(FlexBomReport[i, 7]);
                    }
                }
                FlexBomReport.Rows += 1;
                FlexBomReport[FlexBomReport.Rows - 1, 6] = TQty;
                FlexBomReport[FlexBomReport.Rows - 1, 7] = Math.Round(Value, 2); 
            }
            else
            {
                LoadReportArrow(TxtProdCode.Text);
            }
        }
              
    }
}
