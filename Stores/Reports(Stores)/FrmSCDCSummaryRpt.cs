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
    public partial class FrmSCDCSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        //SqlConnection con;
        //SqlDataReader TheReader;
        //SqlCommand cmd;
        public FrmSCDCSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdGrnSumm.Rows.Count = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport(string ItemCode)
        {
            try
            {
                if (CmbType.Text == "All")
                {
                    Double a = 0.00, z = 0.00;
                    GrdGrnSumm.Cols.Count = 14;
                    GrdGrnSumm.Rows.Count = 3;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dt = BL.SelectSCDCSummary(TxtLocCode.Text, TxtSubCode.Text, TxtItemCode.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess", TxtDcNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdGrnSumm.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                        GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;
                        GrdGrnSumm.Rows[0].AllowMerging = true;
                        GrdGrnSumm.Rows[1].AllowMerging = true;
                        GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdGrnSumm.Rows[1].Visible = false;
                        GrdGrnSumm.Cols[4].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[6].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[8].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[9].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

                        GrdGrnSumm[2, 1] = "Dc No";
                        GrdGrnSumm[2, 2] = "Dc Date";
                        GrdGrnSumm[2, 3] = "JobCard No";
                        GrdGrnSumm[2, 0] = "SubContractor Name";
                        GrdGrnSumm[2, 4] = "Item Code";
                        GrdGrnSumm[2, 5] = "Customer PartNo";
                        GrdGrnSumm[2, 6] = "Item Name";
                        GrdGrnSumm[2, 7] = "JobCard Qty";
                        GrdGrnSumm[2, 8] = "IssueItem Code";
                        GrdGrnSumm[2, 9] = "IssueItem Name";
                        GrdGrnSumm[2, 10] = "Issue Qty";
                        GrdGrnSumm[2, 11] = "Expected Qty";
                        GrdGrnSumm[2, 12] = "UOM";
                        GrdGrnSumm[2, 13] = "Vehicle No";
                        //*** Level One ***//
                        string b = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        int j = 0;
                        int m = 0;
                        for (int k = 0; k < 12; k++)
                        {
                            GrdGrnSumm[m, k] = SW.strCompanyName + "-" + b;
                            GrdGrnSumm[1, k] = "SubContractor DC Summary" + "-" + TxtFrom.Text + "-" + TxtTo.Text;
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdGrnSumm.Rows.Add();
                            GrdGrnSumm[i + 3, 1] = dt.Rows[j]["DesMemoNo"].ToString();
                            GrdGrnSumm[i + 3, 2] = Convert.ToDateTime(dt.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                            GrdGrnSumm[i + 3, 3] = dt.Rows[j]["JobCardNo"].ToString();
                            GrdGrnSumm[i + 3, 0] = SW.SWGet_Name("SubContName", "Tbl_SCDcHd", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            GrdGrnSumm[i + 3, 4] = dt.Rows[j]["ItemCode"].ToString();
                            GrdGrnSumm[i + 3, 5] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                            GrdGrnSumm[i + 3, 6] = dt.Rows[j]["ItemName"].ToString();
                            GrdGrnSumm[i + 3, 7] = dt.Rows[j]["RetQuantity"].ToString();
                            GrdGrnSumm[i + 3, 8] = dt.Rows[j]["IssueItemCode"].ToString();
                            GrdGrnSumm[i + 3, 9] = dt.Rows[j]["IssueItemName"].ToString();
                            if (dt.Rows[j]["IssueQuantity"].ToString() != "")
                            {
                                a = a + Convert.ToDouble(dt.Rows[j]["IssueQuantity"]);
                                GrdGrnSumm[i + 3, 10] = dt.Rows[j]["IssueQuantity"].ToString();
                            }
                            GrdGrnSumm[i + 3, 11] = dt.Rows[j]["RetQuantity"].ToString();
                            //GrdGrnSumm[i + 3, 11] = SW.SWGet_Name("ExpectedQty", "Tbl_SCDcIssue", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            if (Convert.ToString(GrdGrnSumm[i + 3, 11]) != "")
                            {
                                z = z + Convert.ToDouble(GrdGrnSumm[i + 3, 11]);
                            }
                            GrdGrnSumm[i + 3, 12] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                            GrdGrnSumm[i + 3, 13] = dt.Rows[j]["VehicleNo"].ToString();
                            //GrdGrnSumm[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                            j++;
                        }

                        GrdGrnSumm.AutoSizeCols();
                        GrdGrnSumm.Rows.Add();
                        int c = GrdGrnSumm.Rows.Count;
                        GrdGrnSumm[c - 1, 9] = "Total";
                        GrdGrnSumm[c - 1, 10] = a.ToString("0.00");
                        GrdGrnSumm[c - 1, 11] = z.ToString("0.00");
                        //GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                        ////GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                        ////for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                        //{
                        //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 0, 6);
                        //   GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, 0, 10,"Total");
                        //  GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                        //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //}
                        //FlexMatReqVsIssue.Refresh();
                    }
                }
                else if (CmbType.Text == "Shearing")
                {
                   


                    Double a = 0.00, z = 0.00;
                    GrdGrnSumm.Cols.Count = 12;
                    GrdGrnSumm.Rows.Count = 3;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                   // dt = BL.SelectSCDCSummary1(TxtLocCode.Text, TxtSubCode.Text, TxtItemCode.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcessShearing", CmbType.Text, TxtDcNo.Text);

                    dt = BL.SelectSCDCSummary1(TxtLocCode.Text, TxtSubCode.Text, TxtItemName.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcessShearing", CmbType.Text, TxtDcNo.Text);

                    if (dt.Rows.Count > 0)
                    {
                        GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdGrnSumm.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                        GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;
                        GrdGrnSumm.Rows[0].AllowMerging = true;
                        GrdGrnSumm.Rows[1].AllowMerging = true;
                        GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdGrnSumm.Rows[1].Visible = false;
                        GrdGrnSumm.Cols[3].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[5].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[6].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[7].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

                        GrdGrnSumm[2, 1] = "Dc No";
                        GrdGrnSumm[2, 2] = "Dc Date";
                        // GrdGrnSumm[2, 3] = "JobCard No";
                        GrdGrnSumm[2, 0] = "SubContractor Name";
                        GrdGrnSumm[2, 3] = "Item Code";
                        GrdGrnSumm[2, 4] = "Customer PartNo";
                        GrdGrnSumm[2, 5] = "Item Name";
                        GrdGrnSumm[2, 6] = "Issue Qty";
                        // GrdGrnSumm[2, 7] = "JobCard Qty";
                        GrdGrnSumm[2, 7] = "Material Code";
                        GrdGrnSumm[2, 8] = "Material Name";
                       
                        GrdGrnSumm[2, 9] = "Expected Qty";
                        GrdGrnSumm[2, 10] = "UOM";

                        GrdGrnSumm[2, 11] = "Vehicle No";

                       // GrdGrnSumm[2, 1] = "Dc No";
                       // GrdGrnSumm[2, 2] = "Dc Date";
                       //// GrdGrnSumm[2, 3] = "JobCard No";
                       // GrdGrnSumm[2, 0] = "SubContractor Name";
                       // GrdGrnSumm[2, 4] = "Item Code";
                       // GrdGrnSumm[2, 5] = "Customer PartNo";
                       // GrdGrnSumm[2, 6] = "Item Name";
                       //// GrdGrnSumm[2, 7] = "JobCard Qty";
                       // GrdGrnSumm[2, 8] = "Material Code";
                       // GrdGrnSumm[2, 9] = "Material Name";
                       // GrdGrnSumm[2, 10] = "Issue Qty";
                       // GrdGrnSumm[2, 11] = "Expected Qty";
                       // GrdGrnSumm[2, 12] = "Vehicle No";
                        //*** Level One ***//
                        string b = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        int j = 0;
                        int m = 0;
                        for (int k = 0; k < 10; k++)
                        {
                            GrdGrnSumm[m, k] = SW.strCompanyName + "-" + b;
                            GrdGrnSumm[1, k] = "SubContractor DC Summary" + "-" + TxtFrom.Text + "-" + TxtTo.Text;
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdGrnSumm.Rows.Add();
                            GrdGrnSumm[i + 3, 1] = dt.Rows[j]["DesMemoNo"].ToString();
                            GrdGrnSumm[i + 3, 2] = Convert.ToDateTime(dt.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                            //GrdGrnSumm[i + 3, 3] = dt.Rows[j]["JobCardNo"].ToString();
                            GrdGrnSumm[i + 3, 0] = SW.SWGet_Name("SubContName", "Tbl_SCDcHd", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            GrdGrnSumm[i + 3, 3] = dt.Rows[j]["ItemCode"].ToString();
                            GrdGrnSumm[i + 3, 4] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                            GrdGrnSumm[i + 3, 5] = dt.Rows[j]["ItemName"].ToString();
                            if (dt.Rows[j]["IssueQuantity"].ToString() != "")
                            {
                                a = a + Convert.ToDouble(dt.Rows[j]["IssueQuantity"]);
                                GrdGrnSumm[i + 3, 6] = dt.Rows[j]["IssueQuantity"].ToString();
                            }
                            //GrdGrnSumm[i + 3, 7] = dt.Rows[j]["RetQuantity"].ToString();
                            GrdGrnSumm[i + 3, 7] = dt.Rows[j]["IssueItemCode"].ToString();
                            GrdGrnSumm[i + 3, 8] = dt.Rows[j]["IssueItemName"].ToString();
                           
                            GrdGrnSumm[i + 3, 9] = dt.Rows[j]["RetQuantity"].ToString();
                            //GrdGrnSumm[i + 3, 11] = SW.SWGet_Name("ExpectedQty", "Tbl_SCDcIssue", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            if (Convert.ToString(GrdGrnSumm[i + 3, 9]) != "")
                            {
                                z = z + Convert.ToDouble(GrdGrnSumm[i + 3, 9]);
                            }
                            GrdGrnSumm[i + 3, 10] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                            GrdGrnSumm[i + 3, 11] = dt.Rows[j]["VehicleNo"].ToString();
                            //GrdGrnSumm[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                            j++;
                        }

                        GrdGrnSumm.AutoSizeCols();
                        GrdGrnSumm.Rows.Add();
                        int c = GrdGrnSumm.Rows.Count;
                        GrdGrnSumm[c - 1, 5] = "Total";
                        GrdGrnSumm[c - 1, 6] = a.ToString("0.00");
                        GrdGrnSumm[c - 1, 9] = z.ToString("0.00");
                        //GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                        ////GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                        ////for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                        //{
                        //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 0, 6);
                        //   GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, 0, 10,"Total");
                        //  GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                        //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //}
                        //FlexMatReqVsIssue.Refresh();
                    }
                }
                else
                {
                    Double a = 0.00, z = 0.00;
                    GrdGrnSumm.Cols.Count = 16;
                    GrdGrnSumm.Rows.Count = 3;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dt = BL.SelectSCDCSummary1(TxtLocCode.Text, TxtSubCode.Text, TxtItemCode.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess", CmbType.Text, TxtDcNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                        GrdGrnSumm.Tree.Column = 0;
                        //set merging, dragging and freezing permissions
                        GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                        GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;
                        GrdGrnSumm.Rows[0].AllowMerging = true;
                        GrdGrnSumm.Rows[1].AllowMerging = true;
                        GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdGrnSumm.Rows[1].Visible = false;
                        GrdGrnSumm.Cols[4].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[6].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[8].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                        GrdGrnSumm.Cols[9].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

                        GrdGrnSumm[2, 1] = "Dc No";
                        GrdGrnSumm[2, 2] = "Dc Date";
                        GrdGrnSumm[2, 3] = "JobCard No";
                        GrdGrnSumm[2, 0] = "SubContractor Name";
                        GrdGrnSumm[2, 4] = "Item Code";
                        GrdGrnSumm[2, 5] = "Customer PartNo";
                        GrdGrnSumm[2, 6] = "Item Name";
                        GrdGrnSumm[2, 7] = "JobCard Qty";
                        GrdGrnSumm[2, 8] = "IssueItem Code";
                        GrdGrnSumm[2, 9] = "IssueItem Name";
                        GrdGrnSumm[2, 10] = "Operation Name";
                        GrdGrnSumm[2, 11] = "Issue Qty";
                        GrdGrnSumm[2, 12] = "Expected Qty";
                        GrdGrnSumm[2, 13] = "UOM";
                        GrdGrnSumm[2, 14] = "Vehicle No";
                        GrdGrnSumm[2, 15] = "Remarks";
                        //*** Level One ***//
                        string b = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        int j = 0;
                        int m = 0;
                        for (int k = 0; k < 14; k++)
                        {
                            GrdGrnSumm[m, k] = SW.strCompanyName + "-" + b;
                            GrdGrnSumm[1, k] = "SubContractor DC Summary" + "-" + TxtFrom.Text + "-" + TxtTo.Text;
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdGrnSumm.Rows.Add();
                            GrdGrnSumm[i + 3, 1] = dt.Rows[j]["DesMemoNo"].ToString();
                            GrdGrnSumm[i + 3, 2] = Convert.ToDateTime(dt.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                            GrdGrnSumm[i + 3, 3] = dt.Rows[j]["JobCardNo"].ToString();
                            GrdGrnSumm[i + 3, 0] = SW.SWGet_Name("SubContName", "Tbl_SCDcHd", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            GrdGrnSumm[i + 3, 4] = dt.Rows[j]["ItemCode"].ToString();
                            GrdGrnSumm[i + 3, 5] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                            GrdGrnSumm[i + 3, 6] = dt.Rows[j]["ItemName"].ToString();
                            GrdGrnSumm[i + 3, 7] = dt.Rows[j]["RetQuantity"].ToString();
                            GrdGrnSumm[i + 3, 8] = dt.Rows[j]["IssueItemCode"].ToString();
                            GrdGrnSumm[i + 3, 9] = dt.Rows[j]["IssueItemName"].ToString();
                            GrdGrnSumm[i + 3, 10] = dt.Rows[j]["OperationName"].ToString();
                            if (dt.Rows[j]["IssueQuantity"].ToString() != "")
                            {
                                a = a + Convert.ToDouble(dt.Rows[j]["IssueQuantity"]);
                                GrdGrnSumm[i + 3, 11] = dt.Rows[j]["IssueQuantity"].ToString();
                            }
                            GrdGrnSumm[i + 3, 12] = dt.Rows[j]["RetQuantity"].ToString();
                            //GrdGrnSumm[i + 3, 11] = SW.SWGet_Name("ExpectedQty", "Tbl_SCDcIssue", "DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString());
                            if (Convert.ToString(GrdGrnSumm[i + 3, 12]) != "")
                            {
                                z = z + Convert.ToDouble(GrdGrnSumm[i + 3, 12]);
                            }
                           // GrdGrnSumm[i + 3, 13] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString()); 
                            GrdGrnSumm[i + 3, 13] = SW.SWGet_NameThree("UOM", "Tbl_SCDcIssue","DesMemoNo", dt.Rows[j]["DesMemoNo"].ToString(), "JobCardNo",dt.Rows[j]["JobCardNo"].ToString(),"ItemCode", dt.Rows[j]["ItemCode"].ToString()); 

                            GrdGrnSumm[i + 3, 14] = dt.Rows[j]["VehicleNo"].ToString();
                            GrdGrnSumm[i + 3, 15] = dt.Rows[j]["Remarks"].ToString();
                            //GrdGrnSumm[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                            j++;
                        }

                        GrdGrnSumm.AutoSizeCols();
                        GrdGrnSumm.Rows.Add();
                        int c = GrdGrnSumm.Rows.Count;
                        GrdGrnSumm[c - 1, 10] = "Total";
                        GrdGrnSumm[c - 1, 11] = a.ToString("0.00");
                        GrdGrnSumm[c - 1, 12] = z.ToString("0.00");
                        //GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                        ////GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                        ////for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                        //{
                        //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 0, 6);
                        //   GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, 0, 10,"Total");
                        //  GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                        //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                        //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.AboveData;
                        //}
                        //FlexMatReqVsIssue.Refresh();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmMatReqVsIssue_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmMatReqVsIssue_Activated(object sender, EventArgs e)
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
                case "SubContractor":
                    if (CmbType.Text == "General")
                    {
                        string string1 = "SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and DCType='General'";

                        if (TxtLocCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        //if (TxtSubCode.Text != "")
                        //{
                        //    string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        //}
                        if (TxtItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string1, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Shearing")
                    {
                        string string1 = "SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.DesMemoNo = B.DesMemoNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and DCType='Shearing'";

                        if (TxtLocCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        //if (TxtSubCode.Text != "")
                        //{
                        //    string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        //}
                        if (TxtItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string1, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Warehouse")
                    {
                        string string1 = "SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.DesMemoNo = B.DesMemoNo and a.dctype='Warehouse' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                        if (TxtLocCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string1, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }

                    else 
                    {
                        string string1 = "SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        //if (TxtSubCode.Text != "")
                        //{
                        //    string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        //}
                        if (TxtItemCode.Text != "")
                        {
                            string1 = string1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string1 = string1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string1, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                    //if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssItemCode.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssItemCode.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and B.ItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssItemCode.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and C.IssueItemCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssItemCode.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and B.ItemCode = '" + TxtItemCode.Text + "' and C.IssueItemCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}                    
                    //break;

                case "IssueItem":
                    if (CmbType.Text == "General")
                    {
                        string string3 = "SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and a.dctype='General' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        //if (TxtIssItemCode.Text != "")
                        //{
                        //    string3 = string3 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        //}
                        if (TxtSubCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string3, "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    //else if (CmbType.Text == "Shearing")
                    //{
                    //    string string3 = "SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.DesMemoNo = B.DesMemoNo and a.dctype='Shearing'  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                    //    if (TxtLocCode.Text != "")
                    //    {
                    //        string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                    //    }
                    //    //if (TxtIssItemCode.Text != "")
                    //    //{
                    //    //    string3 = string3 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                    //    //}
                    //    if (TxtSubCode.Text != "")
                    //    {
                    //        string3 = string3 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                    //    }
                    //    if (TxtItemCode.Text != "")
                    //    {
                    //        string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    //    }
                    //    if (TxtDcNo.Text != "")
                    //    {
                    //        string3 = string3 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                    //    }
                    //    SW.SWComSearch(string3, "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    else
                    {
                        string string3 = "SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        //if (TxtIssItemCode.Text != "")
                        //{
                        //    string3 = string3 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        //}
                        if (TxtSubCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtDcNo.Text != "")
                        {
                            string3 = string3 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }
                        SW.SWComSearch(string3, "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                         //if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSup.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSup.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and B.ItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSup.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSup.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct C.IssueItemCode,C.IssueItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo = B.DesMemoNo and A.DesMemoNo = C.DesMemoNo and B.DesMemoNo = C.DesMemoNo and A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and B.ItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "C.IssueItemCode", "C.IssueItemName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    break;

                case "Item":
                    if (CmbType.Text == "General")
                    {
                        string string2 = "SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        //if (TxtItemCode.Text != "")
                        //{
                        //    string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        //}
                        if (TxtDcNo.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }

                        SW.SWComSearch(string2, "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Shearing")
                    {
                        //string string2 = "SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        ////string string2 = "SELECT Distinct B.ItemCode,B.ItemName FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo=B.DesMemoNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        string string2 = "SELECT Distinct B.ItemCode,B.ItemName,A.DesMemoNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C where A.DesMemoNo=B.DesMemoNo  And A.DCType ='Shearing' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        //if (TxtItemCode.Text != "")
                        //{
                        //    string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        //}
                        if (TxtDcNo.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }

                       // SW.SWComSearch(string2, "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch(string2, "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else if (CmbType.Text == "Warehouse")
                    {
                        string string2 = "SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and B.ItemCode=D.ItemCode and a.dctype='Warehouse' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                      
                        if (TxtSubCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                   
                        if (TxtDcNo.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }

                        SW.SWComSearch(string2, "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        string string2 = "SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        //if (TxtItemCode.Text != "")
                        //{
                        //    string3 = string3 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        //}
                        if (TxtDcNo.Text != "")
                        {
                            string2 = string2 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDcNo.Text + "'";
                        }

                        SW.SWComSearch(string2, "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                         //if (TxtLocCode.Text != "" && TxtIssItemCode.Text == "" && TxtSup.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text != "" && TxtSup.Text == "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and C.IssueItemCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "CustomePartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text == "" && TxtSup.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text != "" && TxtSup.Text != "")
                    //{
                    //    SW.SWComSearch("SELECT Distinct B.ItemCode,B.ItemName,D.CustomerPartNo FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and C.IssueItemCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "D.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    //}
                    break;

                case "DCNO":
                    if (CmbType.Text == "General")
                    {
                        string string4 = "SELECT Distinct a.DesMemoNo,a.DesMemoDate FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo  and A.DesMemoNo=C.DesMemoNo and a.dctype='General' and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(string4, "DCNO", "a.DesMemoNo", "a.DesMemoDate", this, "where", "Dc No", "Dc Date ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Shearing")
                    {
                        string string4 = "SELECT Distinct a.DesMemoNo,a.DesMemoDate FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.DesMemoNo=B.DesMemoNo  and a.dctype='Shearing' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(string4, "DCNO", "a.DesMemoNo", "a.DesMemoDate", this, "where", "Dc No", "Dc Date ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Warehouse")
                    {
                        string string4 = "SELECT Distinct a.DesMemoNo,a.DesMemoDate FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.DesMemoNo=B.DesMemoNo  and a.dctype='Warehouse' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(string4, "DCNO", "a.DesMemoNo", "a.DesMemoDate", this, "where", "Dc No", "Dc Date ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        string string4 = "SELECT Distinct a.DesMemoNo,a.DesMemoDate FROM Tbl_SCDcHd A,Tbl_SCDcDt B,Tbl_SCDcIssue C,ViwItemAllDetails D where A.DesMemoNo=B.DesMemoNo and A.DesMemoNo=C.DesMemoNo and B.DesMemoNo=C.DesMemoNo and B.ItemCode=D.ItemCode and C.ItemCode=D.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                        if (TxtLocCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtIssItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "c.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                        }
                        if (TxtSubCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(string4, "DCNO", "a.DesMemoNo", "a.DesMemoDate", this, "where", "Dc No", "Dc Date ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "Location":
                    SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocCode.Text = FrmView.listvar;
                    TxtLocName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "DCNO":
                    TxtDcNo.Text = FrmView.listvar;
                    break;
                    
                case "SubContractor":
                    TxtSubCode.Text = FrmView.listvar;
                    TxtSup.Text = FrmView.ListSubVar;
                    TxtItemCode.Focus();
                    break;
                case "IssueItem":
                    TxtIssItemCode.Text = FrmView.listvar;
                    TxtIssItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    TxtIssItemCode.Focus();
                    break;                                   
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            LoadReport(TxtItemCode.Text);
            GrdGrnSumm.AutoSizeCols();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtSup.Clear();
            TxtSubCode.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtDcNo.Clear();
            TxtIssItemCode.Clear();
            TxtIssItemName.Clear();
            GrdGrnSumm.Cols.Count = 7;
            GrdGrnSumm.Rows.Fixed = 3;
            GrdGrnSumm.Rows.Count = 3;
            CmbType.SelectedIndex = -1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //GrdGrnSumm.Rows.Count = 1; 
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdGrnSumm.Rows[0].Visible = true;
                GrdGrnSumm.Rows[0].AllowMerging = true;
                GrdGrnSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdGrnSumm.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdGrnSumm.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("SubContractor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtSup.Clear();
                        TxtSubCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtSup.Clear();
                    TxtSubCode.Clear();
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
        private void TxtIssItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssItemName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("IssueItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtIssItemName.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("IssueItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtIssItemName.Clear();
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtIssItemCode.Clear();
                        TxtSub.Clear();
                        TxtSubName.Clear();
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtItemName.Clear();
                    TxtItemCode.Clear();
                    TxtIssItemCode.Clear();
                    TxtSubName.Clear();
                    TxtSub.Clear();
                }
                else
                {
                    MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtFrom, LblSDate, 0);
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtTo, LblSDate, 0);
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                Callsearch("DCNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void TxtDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("DCNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSup.Clear();
                    TxtSubCode.Clear();
                }
            }
            else
            {
                MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void TxtDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DCNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCSumRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
               
            }
            else
            {
                MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

       

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Shearing" || CmbType.Text == "Warehouse")
            {
                LblIssCode.Visible = false;
                TxtIssItemName.Visible = false;
            }
            else 
            {
                LblIssCode.Visible = true;
                TxtIssItemName.Visible = true;
            }
            
        }
   
    }
}
