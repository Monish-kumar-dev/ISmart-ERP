using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Net.Mail;
using System.Net.Sockets;
using System.IO;
using System.Net;
using System.Xml;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmDayWiseInspection : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction;
        SqlConnection con;
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtAllocate = new DataTable();
        int DiffCol = 0;
        String MonthName = "";
        DataTable DtData1 = new DataTable();
        DataRow DRow1 = null;
        DataTable DtAllocate1 = new DataTable();

        public FrmDayWiseInspection()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            DtData = new DataTable();
            DRow = null;
            DtAllocate = new DataTable();
            DtData.Columns.Add(new DataColumn("CostCategory", typeof(String)));





            for (int i = 0; i < ChkProductList.Items.Count; i++)
            {
                if (ChkProductList.GetItemChecked(i))
                {
                    string str = (string)ChkProductList.Items[i];
                    DRow = DtData.NewRow();
                    DRow["CostCategory"] = str;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                else
                {
                    string str = (string)ChkProductList.Items[i];
                }
            }
            DtData1 = new DataTable();
            DRow1 = null;
            DtAllocate1 = new DataTable();
            DtData1.Columns.Add(new DataColumn("RejType", typeof(String)));

            for (int i = 0; i < ChkListRejType.Items.Count; i++)
            {
                if (ChkListRejType.GetItemChecked(i))
                {
                    string str1 = (string)ChkListRejType.Items[i];
                    DRow1 = DtData1.NewRow();
                    DRow1["RejType"] = str1;
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                else
                {
                    string str1 = (string)ChkListRejType.Items[i];
                }
            }

            lpLoadStock();
        }

        private void lpLoadStock()
        {
            try
            {

                this.Cursor = Cursors.WaitCursor;
                string strFinStDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(0, 4) + "-04-01";
                string strFinEnDate = SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4) + "-03-31";
                int liDateDiff;
                double ldblSubTotal = 0;
                DiffCol = 0;
                con = SW.SwotConnection();
                con.Open();
                DataSet ds = new DataSet();
                DataSet dst = new DataSet();
                Progress.Visible = true;
                DataSet date1 = new DataSet();
                if (CmbRType.Text == "Month Wise")
                {
                    ds = BL.DayWiseInspection(CmbMonth.Text, TxtYear.Text, "", MdlAuto.StrAccYear, "", "", "LoadData", DtAllocate, DtAllocate1,"");
                    dst = BL.DayWiseInspection(CmbMonth.Text, TxtYear.Text, txtsubgrup.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtMainGrp.Text, "Item", DtAllocate, DtAllocate1,"");
                }
                else if (CmbRType.Text == "Day Wise")
                {
                    GrdCostCenter.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdCostCenter.Tree.Column = 0;
                    date1 = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, "", MdlAuto.StrAccYear, "", "", "Dates", DtAllocate, DtAllocate1,"");
                    ds = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, "", MdlAuto.StrAccYear, "", "", "LoadDataDatewise", DtAllocate, DtAllocate1,"");
                    dst = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, txtsubgrup.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtMainGrp.Text, "Itemdatewise", DtAllocate, DtAllocate1,"");
                }
                else if (CmbRType.Text == "Inspector Wise")
                {
                    GrdCostCenter.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdCostCenter.Tree.Column = 0;
                    date1 = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, "", MdlAuto.StrAccYear, "", "", "Dates", DtAllocate, DtAllocate1,"");
                    ds = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, "", MdlAuto.StrAccYear, "", "", "InspectorLoadDataDatewise", DtAllocate, DtAllocate1,"");
                    dst = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, txtsubgrup.Text, MdlAuto.StrAccYear, TxtItemCode.Text, TxtMainGrp.Text, "InspectorItemdatewise", DtAllocate, DtAllocate1,CmbInspby.Text);
                }

                //if (ds.Tables[0].Rows.Count > 0)
                //{
                if (CmbRType.Text == "Month Wise" || CmbRType.Text == "Day Wise")
                {
                    GrdCostCenter.Cols = 0;
                    Progress.Maximum = ds.Tables[0].Rows.Count;
                    GrdCostCenter.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdCostCenter.Rows = 3;
                    GrdCostCenter.FixedRows = 3;
                    GrdCostCenter.Cols = 4;
                    GrdCostCenter.FrozenCols = 4;
                    GrdCostCenter.FrozenRows = 3;
                    Random rnd = new Random();
                    GrdCostCenter.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    

                    GrdCostCenter[1, 0] = "Item Code";
                    GrdCostCenter[1, 1] = "Item Name";
                    GrdCostCenter[1, 2] = "Customer PartNo";
                    GrdCostCenter[1, 3] = "Model";
                    GrdCostCenter.ColumnCollection[2].TextAlign = TextAlignEnum.LeftCenter;
                    
                }
                else
                {
                    GrdCostCenter.Cols = 0;
                    Progress.Maximum = ds.Tables[0].Rows.Count;
                    GrdCostCenter.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdCostCenter.Rows = 3;
                    GrdCostCenter.FixedRows = 3;
                    GrdCostCenter.Cols = 5;
                    GrdCostCenter.FrozenCols = 5;
                    GrdCostCenter.FrozenRows = 3;
                    Random rnd = new Random();
                    GrdCostCenter.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    GrdCostCenter[1, 0] = "Inspector Name";
                    GrdCostCenter[1, 1] = "Item Code";
                    GrdCostCenter[1, 2] = "Item Name";
                    GrdCostCenter[1, 3] = "Customer PartNo";
                    GrdCostCenter[1, 4] = "Model";
                    GrdCostCenter.ColumnCollection[2].TextAlign = TextAlignEnum.LeftCenter;
                }
                   // GrdCostCenter.Cols.Add(monthDays);
                     
                    //for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
                    //{
                    //    GrdCostCenter.Cols += 1;
                    //    GrdCostCenter[1, GrdCostCenter.Cols - 1] = ds.Tables[0].Rows[i]["InspDate"];
                    //}
                   int DayCount = 0;
                   int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex + 1);
                    if (CmbRType.Text == "Month Wise")
                    {
                        for (int i = 1; i <= monthDays; i++)
                        {
                            GrdCostCenter.Cols += 1;
                            GrdCostCenter.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdCostCenter[1, i + 3] = i;
                            GrdCostCenter.AutoSizeCols();
                        }
                    }
                    else if (CmbRType.Text == "Day Wise")
                    {
                        for (int i = 0; i < date1.Tables[0].Rows.Count; i++)
                        {
                            GrdCostCenter.Cols += 1;
                            GrdCostCenter.AllowMerging = AllowMergingEnum.RestrictCols;
                            string days = date1.Tables[0].Rows[i]["days"].ToString();
                            GrdCostCenter[1, i + 4] = days;
                            MonthName = date1.Tables[0].Rows[i]["MonName"].ToString();
                            GrdCostCenter[0, i + 4] = "DAILY INSPECTION FOR : " + (MonthName + '-' + SW.SWDateNow().ToString("yy"));
                            GrdCostCenter.AutoSizeCols();
                        }

                    }
                    else if (CmbRType.Text == "Inspector Wise")
                    {
                        for (int i = 0; i < date1.Tables[0].Rows.Count; i++)
                        {
                            GrdCostCenter.Cols += 1;
                            GrdCostCenter.AllowMerging = AllowMergingEnum.RestrictCols;
                            string days = date1.Tables[0].Rows[i]["days"].ToString();
                            GrdCostCenter[1, i + 5] = days;
                            MonthName = date1.Tables[0].Rows[i]["MonName"].ToString();
                            GrdCostCenter[0, i + 5] = "DAILY INSPECTION FOR : " + (MonthName + '-' + SW.SWDateNow().ToString("yy"));
                            GrdCostCenter.AutoSizeCols();
                        }
                    }

                    DayCount = GrdCostCenter.Cols;


                    GrdCostCenter.Cols += 1;
                    GrdCostCenter[1, GrdCostCenter.Cols - 1] = "Total"; GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Total";
                    //GrdCostCenter.Cols += 1;
                    //GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Difference"; GrdCostCenter[3, GrdCostCenter.Cols - 1] = "Difference";
                    //DiffCol = GrdCostCenter.Cols - 1;
                    //GrdCostCenter.Cols += 1;
                    //GrdCostCenter[2, GrdCostCenter.Cols - 1] = "Pending"; GrdCostCenter[3, GrdCostCenter.Cols - 1] = "Pending";


                    DataTable DTVocuher = new DataTable();

                    for (int i = 0; i < dst.Tables[0].Rows.Count; i++)
                    {
                        if (CmbRType.Text == "Month Wise")
                        {
                            GrdCostCenter.Rows += 1;
                            GrdCostCenter[GrdCostCenter.Rows - 1, 0] = dst.Tables[0].Rows[i]["ItemCode"];
                            GrdCostCenter[GrdCostCenter.Rows - 1, 1] = dst.Tables[0].Rows[i]["ItemName"];
                            GrdCostCenter[GrdCostCenter.Rows - 1, 2] = Convert.ToString(dst.Tables[0].Rows[i]["CustomerPartNo"]);
                            //GrdCostCenter.Cols
                            GrdCostCenter[GrdCostCenter.Rows - 1, 3] = dst.Tables[0].Rows[i]["Model"];
                        }
                        else if (CmbRType.Text == "Day Wise")
                        {
                            GrdCostCenter.Rows += 5;
                            GrdCostCenter.set_IsSubtotal(GrdCostCenter.Rows - 5, true);
                            GrdCostCenter.set_RowOutlineLevel(GrdCostCenter.Rows - 5, 0);
                            GrdCostCenter[GrdCostCenter.Rows - 5, 0] = dst.Tables[0].Rows[i]["ItemCode"];
                            GrdCostCenter[GrdCostCenter.Rows - 5, 1] = dst.Tables[0].Rows[i]["ItemName"];
                            GrdCostCenter[GrdCostCenter.Rows - 5, 2] = Convert.ToString(dst.Tables[0].Rows[i]["CustomerPartNo"]);
                            //GrdCostCenter.Cols
                            GrdCostCenter[GrdCostCenter.Rows - 5, 3] = dst.Tables[0].Rows[i]["Model"];
                            GrdCostCenter[GrdCostCenter.Rows - 4, 3] = "Inspection Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 3, 3] = "Accepted Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 2, 3] = "Rejected Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 1, 3] = "Rejection PPM";
                        }

                        else if (CmbRType.Text == "Inspector Wise")
                        {
                            GrdCostCenter.Rows += 5;
                            GrdCostCenter.set_IsSubtotal(GrdCostCenter.Rows - 5, true);
                            GrdCostCenter.set_RowOutlineLevel(GrdCostCenter.Rows - 5, 0);
                            GrdCostCenter[GrdCostCenter.Rows - 5, 0] = dst.Tables[0].Rows[i]["InspectedBy"];
                            GrdCostCenter[GrdCostCenter.Rows - 5, 1] = dst.Tables[0].Rows[i]["ItemCode"];
                            GrdCostCenter[GrdCostCenter.Rows - 5, 2] = dst.Tables[0].Rows[i]["ItemName"];
                            GrdCostCenter[GrdCostCenter.Rows - 5, 3] = Convert.ToString(dst.Tables[0].Rows[i]["CustomerPartNo"]);
                            //GrdCostCenter.Cols
                            GrdCostCenter[GrdCostCenter.Rows - 5, 4] = dst.Tables[0].Rows[i]["Model"];
                            GrdCostCenter[GrdCostCenter.Rows - 4, 4] = "Inspection Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 3, 4] = "Accepted Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 2, 4] = "Rejected Qty";
                            GrdCostCenter[GrdCostCenter.Rows - 1, 4] = "Rejection PPM";
                        }
                     
                        double dblTotal = 0;
                        if (DayCount > 0)
                        {

                            if (CmbRType.Text == "Month Wise")
                            {
                                for (int j = 4; j <= DayCount-1; j++)
                                {

                                    var Results = from row in ds.Tables[2].AsEnumerable() where ((row.Field<int>("DayNo") == Convert.ToInt16(GrdCostCenter[1, j ].ToString())) && (row.Field<string>("PartCode") == dst.Tables[0].Rows[i]["ItemCode"].ToString())) select row;


                                    GrdCostCenter[GrdCostCenter.Rows - 1, j] = "";
                                    DTVocuher.Rows.Clear();

                                    if (Results.Any())
                                    {
                                        DTVocuher = Results.CopyToDataTable();
                                    }

                                    if (DTVocuher.Rows.Count > 0)
                                    {
                                        GrdCostCenter[GrdCostCenter.Rows - 1,  j] = DTVocuher.Rows[0]["Qty"].ToString();
                                        dblTotal = dblTotal + Convert.ToDouble(DTVocuher.Rows[0]["Qty"]);
                                    }



                                }
                            }
                            else if (CmbRType.Text == "Day Wise")
                            {
                                //DataSet minmax = new DataSet();
                                //minmax = BL.DayWiseInspection(txtFromDate.Text, TxtToDate.Text, "", MdlAuto.StrAccYear, "", "", "MinMax", DtAllocate);
                                for (int j = 4; j <= DayCount-1; j++)
                                {

                                    var Results = from row in ds.Tables[2].AsEnumerable() where ((row.Field<int>("DayNo") == Convert.ToInt16(GrdCostCenter[1, j].ToString())) && (row.Field<string>("PartCode") == dst.Tables[0].Rows[i]["ItemCode"].ToString())
                                                      && (row.Field<String>("Dmonth") == Convert.ToString(GrdCostCenter[0, j ]).Substring(23, Convert.ToString(GrdCostCenter[0, j ]).Length - 26)))
                                                  select row;
                                    string ColName = j.ToString();

                                    GrdCostCenter[GrdCostCenter.Rows - 1, j] = "";
                                    DTVocuher.Rows.Clear();

                                    if (Results.Any())
                                    {
                                        DTVocuher = Results.CopyToDataTable();
                                    }

                                    if (DTVocuher.Rows.Count > 0)
                                    {
                                        GrdCostCenter[GrdCostCenter.Rows - 5, j] = DTVocuher.Rows[0]["Qty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 4, j] = DTVocuher.Rows[0]["InspectionQTY"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 3, j] = DTVocuher.Rows[0]["AcceptedQty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 2, j] = DTVocuher.Rows[0]["RejectionQty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 1, j] = DTVocuher.Rows[0]["ReasonPPM"].ToString();

                                        dblTotal = dblTotal + Convert.ToDouble(DTVocuher.Rows[0]["Qty"]);
                                    }

                                }
                            }

                            else if (CmbRType.Text == "Inspector Wise")
                            {
                                for (int j = 5; j <= DayCount - 1; j++)
                                {

                                    var Results = from row in ds.Tables[2].AsEnumerable()
                                                  where ((row.Field<int>("DayNo") == Convert.ToInt16(GrdCostCenter[1, j].ToString())) && (row.Field<string>("PartCode") == dst.Tables[0].Rows[i]["ItemCode"].ToString())
                                                  && (row.Field<string>("InspectedBy") == dst.Tables[0].Rows[i]["InspectedBy"].ToString())
                                                  && (row.Field<String>("Dmonth") == Convert.ToString(GrdCostCenter[0, j]).Substring(23, Convert.ToString(GrdCostCenter[0, j]).Length - 26)))
                                                  select row;
                                    string ColName = j.ToString();

                                    GrdCostCenter[GrdCostCenter.Rows - 1, j] = "";
                                    DTVocuher.Rows.Clear();

                                    if (Results.Any())
                                    {
                                        DTVocuher = Results.CopyToDataTable();
                                    }

                                    if (DTVocuher.Rows.Count > 0)
                                    {
                                        GrdCostCenter[GrdCostCenter.Rows - 5, j] = DTVocuher.Rows[0]["Qty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 4, j] = DTVocuher.Rows[0]["InspectionQTY"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 3, j] = DTVocuher.Rows[0]["AcceptedQty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 2, j] = DTVocuher.Rows[0]["RejectionQty"].ToString();
                                        GrdCostCenter[GrdCostCenter.Rows - 1, j] = DTVocuher.Rows[0]["ReasonPPM"].ToString();

                                        dblTotal = dblTotal + Convert.ToDouble(DTVocuher.Rows[0]["Qty"]);
                                    }

                                }
                            }
                        }

                        if (CmbRType.Text == "Month Wise")
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1] = Math.Round(dblTotal, 2);
                        }
                        else if (CmbRType.Text == "Day Wise")
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 5, GrdCostCenter.Cols - 1] = Math.Round(dblTotal, 2);
                        }
                        else if (CmbRType.Text == "Inspector Wise")
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 5, GrdCostCenter.Cols - 1] = Math.Round(dblTotal, 2);
                        }
                        //GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 2] = Math.Round(Convert.ToDouble(ds.Tables[1].Rows[i]["CCValue"]), 2) - Math.Round(dblTotal, 2);
                        //GrdCostCenter[GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1] = Convert.ToDouble(GrdCostCenter[GrdCostCenter.Rows - 1, 2]) - Convert.ToDouble(GrdCostCenter[GrdCostCenter.Rows - 1, 3]);
                      
                        
                      //  Progress.Value = i;
                        Num();
                    }

                    GrdCostCenter.Rows += 1;

                    GrdCostCenter[GrdCostCenter.Rows - 1, 1] = "TOTAL";
                    if (CmbRType.Text == "Month Wise")
                    {
                        for (int i = 3; i < GrdCostCenter.Cols; i++)
                        {
                            GrdCostCenter[GrdCostCenter.Rows - 1, i] = GrdCostCenter.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, GrdCostCenter.Rows - 2, i);
                            //GrdCostCenter.set_MergeCol(i, true);
                        }
                    }
                    else if (CmbRType.Text == "Day Wise")
                    {
                        for (int i = 4; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 0]) != "")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 1, i] = TotalQty;
                        }
                        GrdCostCenter.Rows += 3;

                        GrdCostCenter[GrdCostCenter.Rows - 3, 1] = "Inspection Total";
                        GrdCostCenter[GrdCostCenter.Rows - 2, 1] = "Accepted Total";
                        GrdCostCenter[GrdCostCenter.Rows - 1, 1] = "Rejected Total";
                        for (int i = 4; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 3]) == "Inspection Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 3, i] = TotalQty;
                        }
                        for (int i = 4; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 3]) == "Accepted Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 2, i] = TotalQty;
                        }
                        for (int i = 4; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 3]) == "Rejected Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 1, i] = TotalQty;
                        }
                    }
                    else if (CmbRType.Text == "Inspector Wise")
                    {
                        for (int i = 5; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 1]) != "")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 1, i] = TotalQty;
                        }
                        GrdCostCenter.Rows += 3;

                        GrdCostCenter[GrdCostCenter.Rows - 3, 1] = "Inspection Total";
                        GrdCostCenter[GrdCostCenter.Rows - 2, 1] = "Accepted Total";
                        GrdCostCenter[GrdCostCenter.Rows - 1, 1] = "Rejected Total";
                        for (int i = 5; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 4]) == "Inspection Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 3, i] = TotalQty;
                        }
                        for (int i = 5; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 4]) == "Accepted Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 2, i] = TotalQty;
                        }
                        for (int i = 5; i < GrdCostCenter.Cols; i++)
                        {
                            double Day = 0.00;
                            double TotalQty = 0.00;
                            for (int j = 3; j < GrdCostCenter.Rows - 1; j++)
                            {
                                if (Convert.ToString(GrdCostCenter[j, 4]) == "Rejected Qty")
                                {
                                    Day = Convert.ToDouble(GrdCostCenter[j, i]);
                                    TotalQty += Day;
                                }
                            }
                            GrdCostCenter[GrdCostCenter.Rows - 1, i] = TotalQty;
                        }
                    }
                   
                   // GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 2, 0, GrdCostCenter.Cols - 1, "DAILY INSPECTION FOR : " + (CmbMonth.Text.ToUpper() + '-' + SW.SWDateNow().ToString("yy")));
                    if (CmbRType.Text == "Month Wise")
                    {
                        GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdCostCenter.Rows - 1, 0, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, Color.GreenYellow);
                        GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, GrdCostCenter.Cols - 1, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, Color.GreenYellow);
                        GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 2, 0, GrdCostCenter.Cols - 1, "DAILY INSPECTION FOR : " + (CmbMonth.Text.ToUpper() + '-' + SW.SWDateNow().ToString("yy")));
                    }
                    else
                    {
                        GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdCostCenter.Rows - 4, 0, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, Color.GreenYellow);
                        GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, GrdCostCenter.Cols - 4, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, Color.GreenYellow);
                    }
                   
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 2, GrdCostCenter.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 2, GrdCostCenter.Cols - 1, true);
                    //GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, GrdCostCenter.Cols - 1, true);
                    
                    //GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 2, 3, GrdCostCenter.Cols - 1, true);
                    GrdCostCenter.set_MergeRow(0, true);
                    GrdCostCenter.set_MergeRow(1, true);
                    GrdCostCenter.set_MergeCol(0, true);
                   // GrdCostCenter.AllowMerging = AllowMergingEnum.Free;
                    GrdCostCenter.set_MergeCol(1, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols-1, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols - 2, true);
                    GrdCostCenter.set_MergeCol(GrdCostCenter.Cols - 3, true);
                   GrdCostCenter.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdCostCenter.Rows - 1, 0, GrdCostCenter.Rows - 1, GrdCostCenter.Cols - 1, true);
                  
                   

                    GrdCostCenter.AutoSizeCols();
                    GrdCostCenter.set_ColWidth(0, 130);
                    GrdCostCenter.set_ColWidth(1, 220);
                    GrdCostCenter.set_ColWidth(2, 100);
                    GrdCostCenter.set_ColWidth(3, 100);

                    GrdCostCenter.CellAlignment = C1.Win.C1FlexGrid.Classic.AlignmentSettings .flexAlignLeftCenter ;
                //}
                Progress.Visible = false;
                this.Cursor = Cursors.Default;
                //int s = GrdCostCenter.Rows;
            }
            catch (Exception ex)
            {
                this.Cursor = Cursors.Default;
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); 
            }
        }

        private void Num()
        {
            int percent = (int)(((double)Progress.Value / (double)Progress.Maximum) * 100);
            //progressBar1.Refresh();
            Progress.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(Progress.Width / 2 - 10, Progress.Height / 2 - 7));
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdCostCenter.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message,this.Text,MessageBoxButtons.OK,MessageBoxIcon.Error); 
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MainGroup":
                    string str1 = "select distinct b.MainGroupCode,b.MainGroupName from Tbl_ItemHd a,Tbl_MainGroup b where a.Maingroup=b.MainGroupCode ";
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (txtsubgrup.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SubGroup=" + "'" + txtsubgrup.Text + "'";
                        }
                        SW.SWComSearch(str1, "MainGroup", "b.MainGroupCode", "b.MainGroupName", this, "where", "MainGroup Code", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ItemCode":
                    string str = "select distinct b.ItemCode,b.ItemName from Tbl_PrdEntJob a,Tbl_ItemHd b where a.PartNo=b.ItemCode";
                        if (TxtMainGrp.Text != "")
                        {
                            str = str + " " + "and" + " " + "b.MainGroup=" + "'" + TxtMainGrp.Text + "'";
                        }
                        if (txtsubgrup.Text != "")
                        {
                            str = str + "and" + " " + "b.SubGroup=" + "'" + txtsubgrup.Text + "'";
                        }
                        SW.SWComSearch(str, "ItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SubGroup":
                    string str2 = "select distinct b.SubGroupCode,b.SubGroupName from Tbl_ItemHd a,Tbl_ItemSubGroup b where a.SubGroup=b.SubGroupCode ";
                    if (TxtItemCode.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                    }
                    if (TxtMainGrp.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.MainGroup=" + "'" + TxtMainGrp.Text + "'";
                    }
                    SW.SWComSearch(str2, "SubGroup", "b.SubGroupCode", "b.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "MainGroup":
                        TxtMainGrp.Text = FrmView.listvar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "SubGroup":
                        txtsubgrup.Text = FrmView.listvar;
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

        private void BtnPrint_Click(object sender, EventArgs e)
        {

        }

        private void FrmDayWiseInspection_Load(object sender, EventArgs e)
        {
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            txtFromDate.Text = startdate.ToString("dd/MM/yyyy");
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            Progress.Visible = false;
            DataSet DSLoad = new DataSet();
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            ChktypeAll.Checked = true;
            BtnShow.Focus();
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
            CmbInspby.SelectedIndex = -1;
        }

        private void DtpToDate_ValueChanged(object sender, EventArgs e)
        {

        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //DTPFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //DtpToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(DtpToDate.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    DtpToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            SW.SWCntrlsClear(this);
            TxtYear.Text = SW.SWDateNow().ToString("yyyy");
            int s = Convert.ToInt32(SW.SWDateNow().ToString("MM"));
            CmbMonth.SelectedIndex = s - 1;
            GrdCostCenter.Rows = 0;
            GrdCostCenter.Rows = 1;
            DateTime now = DateTime.Now;
            DateTime startdate = new DateTime(now.Year, now.Month, 1);
            txtFromDate.Text = startdate.ToString("dd/MM/yyyy");
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbRType.SelectedIndex = -1;
            CmbRType.SelectedIndex = 0;
        }

        private void chkALLCate_CheckedChanged(object sender, EventArgs e)
        {
            if (chkALLCate.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            }
        }

        private void PicClose_Click(object sender, EventArgs e)
        {
            PnlPend.SendToBack();
            
        }

        private void GrdCostCenter_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdCostCenter_Click(object sender, EventArgs e)
        {
             
        }
        

        private void GrdCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }
      
        private void FrmDayWiseInspection_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtMainGrp_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrp_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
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

        private void TxtMainGrp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrp_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsubgrup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsubgrup_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsubgrup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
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

        private void txtsubgrup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsubgrup_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHelp2.Visible = false;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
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
                lblHelp.Visible = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DayWiseInsp");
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
                lblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void CmbRType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRType.Text == "Month Wise")
            {
                label13.Visible = false;
                label14.Visible = false;
                txtFromDate.Visible = false;
                TxtToDate.Visible = false;
                DTP1.Visible = false;
                DTP2.Visible = false;
                TxtYear.Visible = true;
                label4.Visible = true;
                CmbMonth.Visible = true;
                LblYear.Visible = true;
                LblInspby.Visible = false;
                CmbInspby.Visible = false;

            }
            else if (CmbRType.Text == "Day Wise")
            {
                label13.Visible = true;
                label14.Visible = true;
                txtFromDate.Visible = true;
                TxtToDate.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                TxtYear.Visible = false;
                label4.Visible = false;
                CmbMonth.Visible = false;
                LblYear.Visible = false;
                LblInspby.Visible = false;
                CmbInspby.Visible = false;
            }
            else if (CmbRType.Text == "Inspector Wise")
            {
                label13.Visible = true;
                label14.Visible = true;
                txtFromDate.Visible = true;
                TxtToDate.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                TxtYear.Visible = false;
                label4.Visible = false;
                CmbMonth.Visible = false;
                LblYear.Visible = false;
                LblInspby.Visible = true;
                CmbInspby.Visible = true;
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {

                if (txtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(txtFromDate.Text), "To Date") == false)
                        {
                            txtFromDate.Text = "";
                            txtFromDate.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    TxtToDate.Text = "";
                }
                txtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtToDate.Text != "")
                {
                    if (txtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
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

                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtFromDate_TextChanged(object sender, EventArgs e)
        {
            //DTP2.MinDate = Convert.ToDateTime("01/01/1753");
            //DTP2.MaxDate = Convert.ToDateTime("31/12/9998");
            //if (TxtToDate.Text != "")
            //{
            //    TxtToDate.Text = "";
            //}
            //string k = Convert.ToDateTime(txtFromDate.Text).Month.ToString();
            //DateTime date = Convert.ToDateTime(txtFromDate.Text);
            //int year = date.Year;
            //DateTime first_date = new DateTime(year, Convert.ToInt16(k), 1);
            //string mindate = first_date.ToString("dd/MM/yyyy");
            //DTP2.MinDate = Convert.ToDateTime(mindate);
            //DateTime last_date = new DateTime(year, Convert.ToInt16(k), DateTime.DaysInMonth(Convert.ToInt16(year), Convert.ToInt16(k)));
            //DTP2.MaxDate = last_date;
        }

        private void ChkRejAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRejAll.Checked == true)
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListRejType.Items.Count; i++)
                {
                    ChkListRejType.SetItemChecked(i, false);
                }
            }
        }

        private void CmbInspby_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void CmbInspby_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "";
                CmbInspby.Items.Clear();
                DataSet Dt = new DataSet();
                Dt = BL.DayWiseInspection("", "", "", MdlAuto.StrAccYear, "", "", "InspectedBy", DtAllocate, DtAllocate1,"");
                if (Dt.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Tables[0].Rows.Count; i++)
                    {
                        StrDepartmentName = Dt.Tables[0].Rows[i]["InspectedBy"].ToString();
                        if (StrDepartmentName != "" && StrDepartmentName != null)
                        {
                            CmbInspby.Items.Add(StrDepartmentName);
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
    }
}
