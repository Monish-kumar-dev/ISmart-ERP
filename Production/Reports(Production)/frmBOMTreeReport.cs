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
    public partial class frmBOMTreeReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        DataTable dt = new DataTable();
        SqlConnection con;
      
      
        public frmBOMTreeReport()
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

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        //public void LoadReport(string ItemCode)
        //{
        //    try
        //    {
        //        con = SW.SwotConnection();
        //        con.Open();
        //        DataTable dt = new DataTable();
        //        DataTable dtL1 = new DataTable();
        //        DataTable dtL2 = new DataTable();
        //        dt = BL.SelectBOMTreeReport(ItemCode, "BOM");
        //        if (dt.Rows.Count > 0)
        //        {
                    
        //            FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
        //            FlexBomReport.Rows = 0;
        //            FlexBomReport.Rows = 3;
        //            FlexBomReport.FixedRows = 3;
        //            FlexBomReport.Cols = 4;
                    
        //            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
        //            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, TxtProdCode.Text + " | " + TxtProdName.Text  );
        //            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
        //            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, FlexBomReport.Cols - 1, true);
        //            FlexBomReport.set_MergeRow(0, true);
        //            FlexBomReport.set_MergeRow(1, true); 
        //            FlexBomReport[2, 0] = "ITEM CODE";
        //            FlexBomReport[2, 1] = "ITEM NAME";
        //            FlexBomReport[2, 2] = "NORMS";
        //            FlexBomReport[2, 3] = "UOM";
        //            FlexBomReport.OutlineCol = 0;

        //            //*** Level One ***//
        //            for (int i = 0; i < dt.Rows.Count; i++)
        //            {
        //                FlexBomReport.Rows = FlexBomReport.Rows + 1;
        //                FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
        //                FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
        //                FlexBomReport[FlexBomReport.Rows - 1, 0] = dt.Rows[i]["GrdItemCode"].ToString();
        //                FlexBomReport[FlexBomReport.Rows - 1, 1] = dt.Rows[i]["ItemName"].ToString();
        //                FlexBomReport[FlexBomReport.Rows - 1, 2] = dt.Rows[i]["Norms"].ToString();
        //                FlexBomReport[FlexBomReport.Rows - 1, 3] = dt.Rows[i]["UOM"].ToString();
        //                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
        //                //*** Level Two ***//
        //                dtL1 = BL.SelectBOMTreeReport(dt.Rows[i]["GrdItemCode"].ToString(), "BOM");
        //                if (dtL1.Rows.Count > 0)
        //                {
        //                    for (int j = 0; j < dtL1.Rows.Count; j++)
        //                    {
                                
        //                        FlexBomReport.Rows = FlexBomReport.Rows + 1;
        //                        FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
        //                        FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 1);
                                
        //                        FlexBomReport[FlexBomReport.Rows - 1, 0] = dtL1.Rows[j]["GrdItemCode"].ToString();
        //                        FlexBomReport[FlexBomReport.Rows - 1, 1] = dtL1.Rows[j]["ItemName"].ToString();
        //                        FlexBomReport[FlexBomReport.Rows - 1, 2] = dtL1.Rows[j]["Norms"].ToString();
        //                        FlexBomReport[FlexBomReport.Rows - 1, 3] = dtL1.Rows[j]["UOM"].ToString();
        //                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
        //                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);
        //                        //FlexBomReport.set_IsCollapsed(FlexBomReport.Rows - 1, true);
                               
        //                        //*** Level Three ***//
        //                        dtL2 = BL.SelectBOMTreeReport(dtL1.Rows[j]["GrdItemCode"].ToString(), "BOM");
        //                        if (dtL2.Rows.Count > 0)
        //                        {
        //                            for (int k = 0; k < dtL2.Rows.Count; k++)
        //                            {

        //                                FlexBomReport.Rows = FlexBomReport.Rows + 1;
        //                                //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
        //                                FlexBomReport[FlexBomReport.Rows - 1, 0] = dtL2.Rows[k]["GrdItemCode"].ToString();
        //                                FlexBomReport[FlexBomReport.Rows - 1, 1] = dtL2.Rows[k]["ItemName"].ToString();
        //                                FlexBomReport[FlexBomReport.Rows - 1, 2] = dtL2.Rows[k]["Norms"].ToString();
        //                                FlexBomReport[FlexBomReport.Rows - 1, 3] = dtL2.Rows[k]["UOM"].ToString();
        //                                //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
        //                                FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Red);

        //                            }
        //                        } 

        //                    }
        //                }                
        //            }

        //            //for (int i = 2; i < FlexBomReport.Rows - 1; i++)
        //            //{
        //            //    if (FlexBomReport.get_RowOutlineLevel(i) == 1)
        //            //    {
        //            //        if (FlexBomReport.get_IsCollapsed(i) == false)
        //            //        {
        //            //            FlexBomReport.set_IsCollapsed(i, true);
        //            //        }
        //            //    }
        //            //}

        //            //for (int i = 2; i < FlexBomReport.Rows - 1; i++)
        //            //{
        //            //    if (FlexBomReport.get_RowOutlineLevel(i) == 2)
        //            //    {
        //            //        if (FlexBomReport.get_IsCollapsed(i) == false)
        //            //        {
        //            //            FlexBomReport.set_IsCollapsed(i, true);
        //            //        }
        //            //    }                     
        //            //}

                                  
        //            FlexBomReport.set_ColWidth(0, 150);
        //            FlexBomReport.set_ColWidth(1, 350);
        //            FlexBomReport.Refresh();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);    
        //    }
        //}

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
                dtgroup = BL.SelectBOMTreeReport(MainGroup, SubGroup, "", "Category");
                if (TxtProdCode.Text == "")
                {
                    FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    FlexBomReport.Rows = 3;
                    FlexBomReport.FixedRows = 3;
                    FlexBomReport.Cols = 18;
                    
                    int maxrow = 0;

                    if (dtgroup.Rows.Count > 0)
                    { 
                        for (int s = 0; s < dtgroup.Rows.Count; s++)
                        {
                            dt = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtgroup.Rows[s]["ItemCode"].ToString(), "BOM");
                            if (dt.Rows.Count > 0)
                            {
                                if (s == 0)
                                {
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, dtgroup.Rows[s]["ItemCode"].ToString() + " | " + dtgroup.Rows[s]["ItemName"].ToString() + " | " + dtgroup.Rows[s]["CustomerPartNo"].ToString());
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, FlexBomReport.Cols - 1, true);
                                    FlexBomReport.set_MergeRow(0, true);
                                    FlexBomReport.set_MergeRow(1, true);
                                }
                                else
                                {
                                    FlexBomReport.Rows += 1;
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
                                    FlexBomReport.Rows += 1;
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, dtgroup.Rows[s]["ItemCode"].ToString() + " | " + dtgroup.Rows[s]["ItemName"].ToString() + " | " + dtgroup.Rows[s]["CustomerPartNo"].ToString());
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, FlexBomReport.Rows - 2, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexBomReport.Rows - 2, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                    FlexBomReport.set_MergeRow(FlexBomReport.Rows - 1, true);
                                    FlexBomReport.set_MergeRow(FlexBomReport.Rows - 2, true);
                                    FlexBomReport.Rows += 1;
                                    FlexBomReport.set_MergeRow(FlexBomReport.Rows - 1, true);
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexBomReport.Rows - 3, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Lavender);
                                }
                                FlexBomReport[FlexBomReport.Rows - 1, 0] = "LEVEL";
                                FlexBomReport[FlexBomReport.Rows - 1, 1] = "ITEM CODE";
                                FlexBomReport[FlexBomReport.Rows - 1, 2] = "CUSTOMER PARTNO";
                                FlexBomReport[FlexBomReport.Rows - 1, 3] = "ITEM NAME";
                                FlexBomReport[FlexBomReport.Rows - 1, 4] = "NORMS";
                                FlexBomReport[FlexBomReport.Rows - 1, 5] = "UOM";
                                FlexBomReport[FlexBomReport.Rows - 1, 6] = "STANDARD";
                                FlexBomReport[FlexBomReport.Rows - 1, 7] = "GRADE";
                                FlexBomReport[FlexBomReport.Rows - 1, 8] = "FG WEIGHT";
                                FlexBomReport[FlexBomReport.Rows - 1, 9] = "LENGTH";
                                FlexBomReport[FlexBomReport.Rows - 1, 10] = "WIDTH";
                                FlexBomReport[FlexBomReport.Rows - 1, 11] = "THICKNESS";
                                FlexBomReport[FlexBomReport.Rows - 1, 12] = "NCPB";
                                FlexBomReport[FlexBomReport.Rows - 1, 13] = "SECTION WEIGHT";
                                FlexBomReport[FlexBomReport.Rows - 1, 14] = "BLANK WEIGHT";
                                FlexBomReport[FlexBomReport.Rows - 1, 15] = "SCRAP(%)";
                                FlexBomReport[FlexBomReport.Rows - 1, 16] = "CATEGORY CODE";
                                FlexBomReport[FlexBomReport.Rows - 1, 17] = "CATEGORY NAME";
                                //FlexBomReport.OutlineCol = 0;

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
                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dt.Rows[i]["Quantity"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dt.Rows[i]["UOM"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dt.Rows[i]["Standard"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dt.Rows[i]["Grade"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dt.Rows[i]["FGWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dt.Rows[i]["Length"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dt.Rows[i]["Width"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dt.Rows[i]["Thickness"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dt.Rows[i]["NCPB"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dt.Rows[i]["SectionWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dt.Rows[i]["BlankWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dt.Rows[i]["ScrapPer"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dt.Rows[i]["CategoryCode"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dt.Rows[i]["CategoryName"].ToString();
                                    //if (dt.Rows[i]["EqualItemCode"].ToString() != "")
                                    //{
                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = dt.Rows[i]["EqualItemCode"].ToString();
                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = dt.Rows[i]["EqualItemName"].ToString(); 
                                    //}

                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
                                    //*** Level Two ***//
                                    dtL1 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dt.Rows[i]["MaterialCode"].ToString(), "BOM");
                                    if (dtL1.Rows.Count > 0)
                                    {
                                        for (int j = 0; j < dtL1.Rows.Count; j++)
                                        {
                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                            //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 1);
                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "II";
                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "   " + dtL1.Rows[j]["MaterialCode"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "   " + dtL1.Rows[j]["ItemName"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "   " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL1.Rows[j]["Quantity"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL1.Rows[j]["UOM"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL1.Rows[j]["Standard"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL1.Rows[j]["Grade"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL1.Rows[j]["FGWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL1.Rows[j]["Length"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL1.Rows[j]["Width"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL1.Rows[j]["Thickness"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL1.Rows[j]["NCPB"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL1.Rows[j]["SectionWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL1.Rows[j]["BlankWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL1.Rows[j]["ScrapPer"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL1.Rows[j]["CategoryCode"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL1.Rows[j]["CategoryName"].ToString();
                                            //if (dtL1.Rows[j]["EqualItemCode"].ToString() != "")
                                            //{
                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "   " + dtL1.Rows[j]["EqualItemCode"].ToString();
                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "   " + dtL1.Rows[j]["EqualItemName"].ToString(); 
                                            //}
                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);
                                            //FlexBomReport.set_IsCollapsed(FlexBomReport.Rows - 1, true);

                                            //*** Level Three ***//
                                            dtL2 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL1.Rows[j]["MaterialCode"].ToString(), "BOM");
                                            if (dtL2.Rows.Count > 0)
                                            {
                                                for (int k = 0; k < dtL2.Rows.Count; k++)
                                                {
                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "III";
                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "       " + dtL2.Rows[k]["MaterialCode"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "       " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "       " + dtL2.Rows[k]["ItemName"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL2.Rows[k]["Quantity"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL2.Rows[k]["UOM"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL2.Rows[k]["Standard"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL2.Rows[k]["Grade"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL2.Rows[k]["FGWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL2.Rows[k]["Length"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL2.Rows[k]["Width"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL2.Rows[k]["Thickness"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL2.Rows[k]["NCPB"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL2.Rows[k]["SectionWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL2.Rows[k]["BlankWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL2.Rows[k]["ScrapPer"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL2.Rows[k]["CategoryCode"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL2.Rows[k]["CategoryName"].ToString();
                                                    //if (dtL2.Rows[k]["EqualItemCode"].ToString() != "")
                                                    //{
                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "       " + dtL2.Rows[k]["EqualItemCode"].ToString();
                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "       " + dtL2.Rows[k]["EqualItemName"].ToString(); 
                                                    //}

                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkMagenta);

                                                    //*** Level Four ***//
                                                    dtL3 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL2.Rows[k]["MaterialCode"].ToString(), "BOM");
                                                    if (dtL3.Rows.Count > 0)
                                                    {
                                                        for (int l = 0; l < dtL3.Rows.Count; l++)
                                                        {
                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "IV";
                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "         " + dtL3.Rows[l]["MaterialCode"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "         " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "         " + dtL3.Rows[l]["ItemName"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL3.Rows[l]["Quantity"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL3.Rows[l]["UOM"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL3.Rows[l]["Standard"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL3.Rows[l]["Grade"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL3.Rows[l]["FGWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL3.Rows[l]["Length"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL3.Rows[l]["Width"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL3.Rows[l]["Thickness"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL3.Rows[l]["NCPB"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL3.Rows[l]["SectionWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL3.Rows[l]["BlankWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL3.Rows[l]["ScrapPer"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL3.Rows[l]["CategoryCode"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL3.Rows[l]["CategoryName"].ToString();
                                                            //if (dtL3.Rows[l]["EqualItemCode"].ToString() != "")
                                                            //{
                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "         " + dtL3.Rows[l]["EqualItemCode"].ToString();
                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "         " + dtL3.Rows[l]["EqualItemName"].ToString();
                                                            //}

                                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkGreen);

                                                            //*** Level Five ***//
                                                            dtL4 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL3.Rows[l]["MaterialCode"].ToString(), "BOM");
                                                            if (dtL4.Rows.Count > 0)
                                                            {
                                                                for (int m = 0; m < dtL4.Rows.Count; m++)
                                                                {
                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "V";
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "           " + dtL4.Rows[m]["MaterialCode"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "           " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "           " + dtL4.Rows[m]["ItemName"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL4.Rows[m]["Quantity"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL4.Rows[m]["UOM"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL4.Rows[m]["Standard"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL4.Rows[m]["Grade"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL4.Rows[m]["FGWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL4.Rows[m]["Length"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL4.Rows[m]["Width"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL4.Rows[m]["Thickness"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL4.Rows[m]["NCPB"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL4.Rows[m]["SectionWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL4.Rows[m]["BlankWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL4.Rows[m]["ScrapPer"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL4.Rows[m]["CategoryCode"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL4.Rows[m]["CategoryName"].ToString();
                                                                    //if (dtL4.Rows[m]["EqualItemCode"].ToString() != "")
                                                                    //{
                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "           " + dtL4.Rows[m]["EqualItemCode"].ToString();
                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "           " + dtL4.Rows[m]["EqualItemName"].ToString();
                                                                    //}

                                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Crimson);

                                                                    //*** Level Six ***//
                                                                    dtL5 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL4.Rows[m]["MaterialCode"].ToString(), "BOM");
                                                                    if (dtL5.Rows.Count > 0)
                                                                    {
                                                                        for (int n = 0; n < dtL5.Rows.Count; n++)
                                                                        {
                                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "VI";
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "             " + dtL5.Rows[n]["MaterialCode"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "             " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "             " + dtL5.Rows[n]["ItemName"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL5.Rows[n]["Quantity"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL5.Rows[n]["UOM"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL5.Rows[n]["Standard"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL5.Rows[n]["Grade"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL5.Rows[n]["FGWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL5.Rows[n]["Length"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL5.Rows[n]["Width"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL5.Rows[n]["Thickness"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL5.Rows[n]["NCPB"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL5.Rows[n]["SectionWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL5.Rows[n]["BlankWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL5.Rows[n]["ScrapPer"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL5.Rows[n]["CategoryCode"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL5.Rows[n]["CategoryName"].ToString();
                                                                            //if (dtL5.Rows[n]["EqualItemCode"].ToString() != "")
                                                                            //{
                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "             " + dtL5.Rows[n]["EqualItemCode"].ToString();
                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "             " + dtL5.Rows[n]["EqualItemName"].ToString();
                                                                            //}

                                                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOliveGreen);

                                                                            //*** Level Seven ***//
                                                                            dtL6 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL5.Rows[n]["MaterialCode"].ToString(), "BOM");
                                                                            if (dtL6.Rows.Count > 0)
                                                                            {
                                                                                for (int o = 0; o < dtL6.Rows.Count; o++)
                                                                                {
                                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "VII";
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "               " + dtL6.Rows[o]["MaterialCode"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "               " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "               " + dtL6.Rows[o]["ItemName"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL6.Rows[o]["Quantity"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL6.Rows[o]["UOM"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL6.Rows[o]["Standard"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL6.Rows[o]["Grade"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL6.Rows[o]["FGWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL6.Rows[o]["Length"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL6.Rows[o]["Width"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL6.Rows[o]["Thickness"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL6.Rows[o]["NCPB"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL6.Rows[o]["SectionWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL6.Rows[o]["BlankWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL6.Rows[o]["ScrapPer"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL6.Rows[o]["CategoryCode"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL6.Rows[o]["CategoryName"].ToString();
                                                                                    //if (dtL6.Rows[o]["EqualItemCode"].ToString() != "")
                                                                                    //{
                                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "               " + dtL6.Rows[o]["EqualItemCode"].ToString();
                                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "               " + dtL6.Rows[o]["EqualItemName"].ToString();
                                                                                    //}
                                                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOrange);

                                                                                    //*** Level Eight ***//
                                                                                    dtL7 = BL.SelectBOMTreeReport(MainGroup, SubGroup, dtL6.Rows[o]["MaterialCode"].ToString(), "BOM");
                                                                                    if (dtL7.Rows.Count > 0)
                                                                                    {
                                                                                        for (int p = 0; p < dtL7.Rows.Count; p++)
                                                                                        {
                                                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "VIII";
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "                 " + dtL7.Rows[p]["MaterialCode"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "                 " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "                 " + dtL7.Rows[p]["ItemName"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL7.Rows[p]["Quantity"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL7.Rows[p]["UOM"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL7.Rows[p]["Standard"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL7.Rows[p]["Grade"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL7.Rows[p]["FGWeight"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL7.Rows[p]["Length"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL7.Rows[p]["Width"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL7.Rows[p]["Thickness"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL7.Rows[p]["NCPB"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL7.Rows[p]["SectionWeight"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL7.Rows[p]["BlankWeight"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL7.Rows[p]["ScrapPer"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL7.Rows[p]["CategoryCode"].ToString();
                                                                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL7.Rows[p]["CategoryName"].ToString();
                                                                                            //if (dtL7.Rows[p]["EqualItemCode"].ToString() != "")
                                                                                            //{
                                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "                 " + dtL7.Rows[p]["EqualItemCode"].ToString();
                                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "                 " + dtL7.Rows[p]["EqualItemName"].ToString();
                                                                                            //}
                                                                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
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

                                FlexBomReport.set_ColWidth(0, 50);
                                FlexBomReport.set_ColWidth(1, 160);
                                FlexBomReport.set_ColWidth(2, 150);
                                FlexBomReport.set_ColWidth(3, 250);
                                FlexBomReport.set_ColWidth(4, 70);
                                FlexBomReport.set_ColWidth(6, 160);
                                FlexBomReport.set_ColWidth(7, 250);
                                //FlexBomReport.Refresh();                                
                            }
                            //maxrow = dt.Rows.Count + dtL1.Rows.Count + dtL2.Rows.Count + dtL3.Rows.Count + dtL4.Rows.Count + dtL5.Rows.Count + dtL6.Rows.Count + dtL7.Rows.Count;
                            maxrow = 14;
                        }
                    }
                }
                else
                {
                    dt = BL.SelectBOMTreeReport("" ,"", ItemCode, "BOM");
                    if (dt.Rows.Count > 0)
                    {

                        FlexBomReport.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        FlexBomReport.Rows = 0;
                        FlexBomReport.Rows = 3;
                        FlexBomReport.FixedRows = 3;
                        FlexBomReport.Cols = 18;

                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlexBomReport.Cols - 1, "BILL OF MATERIAL");
                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, FlexBomReport.Cols - 1, TxtProdCode.Text + " | " + TxtProdName.Text);
                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, FlexBomReport.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, FlexBomReport.Cols - 1, true);
                        FlexBomReport.set_MergeRow(0, true);
                        FlexBomReport.set_MergeRow(1, true);
                        FlexBomReport[2, 0] = "LEVEL";
                        FlexBomReport[2, 1] = "ITEM CODE";
                        FlexBomReport[2, 2] = "CUSTOMER PARTNO";
                        FlexBomReport[2, 3] = "ITEM NAME";
                        FlexBomReport[2, 4] = "NORMS";
                        FlexBomReport[2, 5] = "UOM";
                        FlexBomReport[2, 6] = "STANDARD";
                        FlexBomReport[2, 7] = "GRADE";
                        FlexBomReport[2, 8] = "FG WEIGHT";
                        FlexBomReport[2, 9] = "LENGTH";
                        FlexBomReport[2, 10] = "WIDTH";
                        FlexBomReport[2, 11] = "THICKNESS";
                        FlexBomReport[2, 12] = "NCPB";
                        FlexBomReport[2, 13] = "SECTION WEIGHT";
                        FlexBomReport[2, 14] = "BLANK WEIGHT";
                        FlexBomReport[2, 15] = "SCRAP(%)";
                        FlexBomReport[2, 16] = "CATEGORY CODE";
                        FlexBomReport[2, 17] = "CATEGORY NAME";
                        //FlexBomReport.OutlineCol = 0;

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
                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dt.Rows[i]["Quantity"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dt.Rows[i]["UOM"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dt.Rows[i]["Standard"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dt.Rows[i]["Grade"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dt.Rows[i]["FGWeight"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dt.Rows[i]["Length"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dt.Rows[i]["Width"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dt.Rows[i]["Thickness"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dt.Rows[i]["NCPB"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dt.Rows[i]["SectionWeight"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dt.Rows[i]["BlankWeight"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dt.Rows[i]["ScrapPer"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dt.Rows[i]["CategoryCode"].ToString();
                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dt.Rows[i]["CategoryName"].ToString();
                            //if (dt.Rows[i]["EqualItemCode"].ToString() != "")
                            //{
                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = dt.Rows[i]["EqualItemCode"].ToString();
                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = dt.Rows[i]["EqualItemName"].ToString(); 
                            //}

                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 0);
                            //*** Level Two ***//
                            dtL1 = BL.SelectBOMTreeReport("", "", dt.Rows[i]["MaterialCode"].ToString(), "BOM");
                            if (dtL1.Rows.Count > 0)
                            {
                                for (int j = 0; j < dtL1.Rows.Count; j++)
                                {

                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                    //FlexBomReport.set_IsSubtotal(FlexBomReport.Rows - 1, true);
                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 1);
                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "II";
                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "   " + dtL1.Rows[j]["MaterialCode"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "   " + dtL1.Rows[j]["ItemName"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "   " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL1.Rows[j]["MaterialCode"].ToString());
                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL1.Rows[j]["Quantity"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL1.Rows[j]["UOM"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL1.Rows[j]["Standard"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL1.Rows[j]["Grade"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL1.Rows[j]["FGWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL1.Rows[j]["Length"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL1.Rows[j]["Width"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL1.Rows[j]["Thickness"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL1.Rows[j]["NCPB"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL1.Rows[j]["SectionWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL1.Rows[j]["BlankWeight"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL1.Rows[j]["ScrapPer"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL1.Rows[j]["CategoryCode"].ToString();
                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL1.Rows[j]["CategoryName"].ToString();
                                    //if (dtL1.Rows[j]["EqualItemCode"].ToString() != "")
                                    //{
                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "   " + dtL1.Rows[j]["EqualItemCode"].ToString();
                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "   " + dtL1.Rows[j]["EqualItemName"].ToString(); 
                                    //}
                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkBlue);
                                    //FlexBomReport.set_IsCollapsed(FlexBomReport.Rows - 1, true);

                                    //*** Level Three ***//
                                    dtL2 = BL.SelectBOMTreeReport("", "", dtL1.Rows[j]["MaterialCode"].ToString(), "BOM");
                                    if (dtL2.Rows.Count > 0)
                                    {
                                        for (int k = 0; k < dtL2.Rows.Count; k++)
                                        {

                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "III";
                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "       " + dtL2.Rows[k]["MaterialCode"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "       " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL2.Rows[k]["MaterialCode"].ToString());
                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "       " + dtL2.Rows[k]["ItemName"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL2.Rows[k]["Quantity"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL2.Rows[k]["UOM"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL2.Rows[k]["Standard"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL2.Rows[k]["Grade"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL2.Rows[k]["FGWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL2.Rows[k]["Length"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL2.Rows[k]["Width"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL2.Rows[k]["Thickness"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL2.Rows[k]["NCPB"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL2.Rows[k]["SectionWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL2.Rows[k]["BlankWeight"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL2.Rows[k]["ScrapPer"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL2.Rows[k]["CategoryCode"].ToString();
                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL2.Rows[k]["CategoryName"].ToString();
                                            //if (dtL2.Rows[k]["EqualItemCode"].ToString() != "")
                                            //{
                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "       " + dtL2.Rows[k]["EqualItemCode"].ToString();
                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "       " + dtL2.Rows[k]["EqualItemName"].ToString(); 
                                            //}

                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkMagenta);

                                            //*** Level Four ***//
                                            dtL3 = BL.SelectBOMTreeReport("", "", dtL2.Rows[k]["MaterialCode"].ToString(), "BOM");
                                            if (dtL3.Rows.Count > 0)
                                            {
                                                for (int l = 0; l < dtL3.Rows.Count; l++)
                                                {

                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "IV";
                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "         " + dtL3.Rows[l]["MaterialCode"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "         " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL3.Rows[l]["MaterialCode"].ToString());
                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "         " + dtL3.Rows[l]["ItemName"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL3.Rows[l]["Quantity"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL3.Rows[l]["UOM"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL3.Rows[l]["Standard"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL3.Rows[l]["Grade"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL3.Rows[l]["FGWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL3.Rows[l]["Length"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL3.Rows[l]["Width"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL3.Rows[l]["Thickness"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL3.Rows[l]["NCPB"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL3.Rows[l]["SectionWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL3.Rows[l]["BlankWeight"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL3.Rows[l]["ScrapPer"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL3.Rows[l]["CategoryCode"].ToString();
                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL3.Rows[l]["CategoryName"].ToString();
                                                    //if (dtL3.Rows[l]["EqualItemCode"].ToString() != "")
                                                    //{
                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "         " + dtL3.Rows[l]["EqualItemCode"].ToString();
                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "         " + dtL3.Rows[l]["EqualItemName"].ToString();
                                                    //}

                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkGreen);

                                                    //*** Level Five ***//
                                                    dtL4 = BL.SelectBOMTreeReport("", "", dtL3.Rows[l]["MaterialCode"].ToString(), "BOM");
                                                    if (dtL4.Rows.Count > 0)
                                                    {
                                                        for (int m = 0; m < dtL4.Rows.Count; m++)
                                                        {

                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "V";
                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "           " + dtL4.Rows[m]["MaterialCode"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "           " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL4.Rows[m]["MaterialCode"].ToString());
                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "           " + dtL4.Rows[m]["ItemName"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL4.Rows[m]["Quantity"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL4.Rows[m]["UOM"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL4.Rows[m]["Standard"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL4.Rows[m]["Grade"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL4.Rows[m]["FGWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL4.Rows[m]["Length"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL4.Rows[m]["Width"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL4.Rows[m]["Thickness"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL4.Rows[m]["NCPB"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL4.Rows[m]["SectionWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL4.Rows[m]["BlankWeight"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL4.Rows[m]["ScrapPer"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL4.Rows[m]["CategoryCode"].ToString();
                                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL4.Rows[m]["CategoryName"].ToString();
                                                            //if (dtL4.Rows[m]["EqualItemCode"].ToString() != "")
                                                            //{
                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "           " + dtL4.Rows[m]["EqualItemCode"].ToString();
                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "           " + dtL4.Rows[m]["EqualItemName"].ToString();
                                                            //}

                                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.Crimson);

                                                            //*** Level Six ***//
                                                            dtL5 = BL.SelectBOMTreeReport("", "", dtL4.Rows[m]["MaterialCode"].ToString(), "BOM");
                                                            if (dtL5.Rows.Count > 0)
                                                            {
                                                                for (int n = 0; n < dtL5.Rows.Count; n++)
                                                                {

                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "VI";
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "             " + dtL5.Rows[n]["MaterialCode"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "             " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL5.Rows[n]["MaterialCode"].ToString());
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "             " + dtL5.Rows[n]["ItemName"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL5.Rows[n]["Quantity"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL5.Rows[n]["UOM"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL5.Rows[n]["Standard"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL5.Rows[n]["Grade"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL5.Rows[n]["FGWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL5.Rows[n]["Length"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL5.Rows[n]["Width"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL5.Rows[n]["Thickness"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL5.Rows[n]["NCPB"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL5.Rows[n]["SectionWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL5.Rows[n]["BlankWeight"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL5.Rows[n]["ScrapPer"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL5.Rows[n]["CategoryCode"].ToString();
                                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL5.Rows[n]["CategoryName"].ToString();
                                                                    //if (dtL5.Rows[n]["EqualItemCode"].ToString() != "")
                                                                    //{
                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "             " + dtL5.Rows[n]["EqualItemCode"].ToString();
                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "             " + dtL5.Rows[n]["EqualItemName"].ToString();
                                                                    //}

                                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                                    FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOliveGreen);

                                                                    //*** Level Seven ***//
                                                                    dtL6 = BL.SelectBOMTreeReport("", "", dtL5.Rows[n]["MaterialCode"].ToString(), "BOM");
                                                                    if (dtL6.Rows.Count > 0)
                                                                    {
                                                                        for (int o = 0; o < dtL6.Rows.Count; o++)
                                                                        {

                                                                            FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                            //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 0] = "VII";
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 1] = "               " + dtL6.Rows[o]["MaterialCode"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 2] = "               " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL6.Rows[o]["MaterialCode"].ToString());
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 3] = "               " + dtL6.Rows[o]["ItemName"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL6.Rows[o]["Quantity"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL6.Rows[o]["UOM"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL6.Rows[o]["Standard"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL6.Rows[o]["Grade"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL6.Rows[o]["FGWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL6.Rows[o]["Length"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL6.Rows[o]["Width"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL6.Rows[o]["Thickness"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL6.Rows[o]["NCPB"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL6.Rows[o]["SectionWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL6.Rows[o]["BlankWeight"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL6.Rows[o]["ScrapPer"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL6.Rows[o]["CategoryCode"].ToString();
                                                                            FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL6.Rows[o]["CategoryName"].ToString();
                                                                            //if (dtL6.Rows[o]["EqualItemCode"].ToString() != "")
                                                                            //{
                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "               " + dtL6.Rows[o]["EqualItemCode"].ToString();
                                                                            //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "               " + dtL6.Rows[o]["EqualItemName"].ToString();
                                                                            //}
                                                                            //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
                                                                            FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, Color.DarkOrange);

                                                                            //*** Level Eight ***//
                                                                            dtL7 = BL.SelectBOMTreeReport("", "", dtL6.Rows[o]["MaterialCode"].ToString(), "BOM");
                                                                            if (dtL7.Rows.Count > 0)
                                                                            {
                                                                                for (int p = 0; p < dtL7.Rows.Count; p++)
                                                                                {

                                                                                    FlexBomReport.Rows = FlexBomReport.Rows + 1;
                                                                                    //FlexBomReport.set_RowOutlineLevel(FlexBomReport.Rows - 1, 2);
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 0] = "VIII";
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 1] = "                 " + dtL7.Rows[p]["MaterialCode"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 2] = "                 " + SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dtL7.Rows[p]["MaterialCode"].ToString());
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 3] = "                 " + dtL7.Rows[p]["ItemName"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 4] = dtL7.Rows[p]["Quantity"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 5] = dtL7.Rows[p]["UOM"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 6] = dtL7.Rows[p]["Standard"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 7] = dtL7.Rows[p]["Grade"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 8] = dtL7.Rows[p]["FGWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 9] = dtL7.Rows[p]["Length"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 10] = dtL7.Rows[p]["Width"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 11] = dtL7.Rows[p]["Thickness"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 12] = dtL7.Rows[p]["NCPB"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 13] = dtL7.Rows[p]["SectionWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 14] = dtL7.Rows[p]["BlankWeight"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 15] = dtL7.Rows[p]["ScrapPer"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 16] = dtL7.Rows[p]["CategoryCode"].ToString();
                                                                                    FlexBomReport[FlexBomReport.Rows - 1, 17] = dtL7.Rows[p]["CategoryName"].ToString();
                                                                                    //if (dtL7.Rows[p]["EqualItemCode"].ToString() != "")
                                                                                    //{
                                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 5] = "                 " + dtL7.Rows[p]["EqualItemCode"].ToString();
                                                                                    //    FlexBomReport[FlexBomReport.Rows - 1, 6] = "                 " + dtL7.Rows[p]["EqualItemName"].ToString();
                                                                                    //}
                                                                                    //FlexBomReport.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexBomReport.Rows - 1, 0, FlexBomReport.Rows - 1, FlexBomReport.Cols - 1, true);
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

                        //for (int i = 2; i < FlexBomReport.Rows - 1; i++)
                        //{
                        //    if (FlexBomReport.get_RowOutlineLevel(i) == 1)
                        //    {
                        //        if (FlexBomReport.get_IsCollapsed(i) == false)
                        //        {
                        //            FlexBomReport.set_IsCollapsed(i, true);
                        //        }
                        //    }
                        //}

                        //for (int i = 2; i < FlexBomReport.Rows - 1; i++)
                        //{
                        //    if (FlexBomReport.get_RowOutlineLevel(i) == 2)
                        //    {
                        //        if (FlexBomReport.get_IsCollapsed(i) == false)
                        //        {
                        //            FlexBomReport.set_IsCollapsed(i, true);
                        //        }
                        //    }                     
                        //}


                        FlexBomReport.set_ColWidth(0, 50);
                        FlexBomReport.set_ColWidth(1, 160);
                        FlexBomReport.set_ColWidth(2, 150);
                        FlexBomReport.set_ColWidth(3, 250);
                        FlexBomReport.set_ColWidth(4, 70);
                        FlexBomReport.set_ColWidth(6, 160);
                        FlexBomReport.set_ColWidth(7, 250);
                        FlexBomReport.Refresh();
                    }
                }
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
                    SW.SWComSearch("select distinct a.ItemCode,b.CustomerPartNo,a.ItemName,a.UOM,a.Model from ViwItem a,Tbl_ItemHd  B   Where  a.ItemCode=b.ItemCode and  a.MainGroup = '" + TxtMainGroupCode.Text + "' and a.SubGroup = '" + TxtProdCategoryCode.Text + "' and a.ItemCode in (Select partCode from Tbl_BomHd)", "Product", "a.ItemCode", "b.CustomerPartNo", this, "where", "Product Code", "Customer PartNo ", "Desc", "a.ItemName", "Product Name", "a.UOM", "UOM", "a.Model", "Model", "", "", "", "", "", 0, "");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexBomReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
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

        private void TxtMaingroup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOMTreeReport");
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
              
    }
}
