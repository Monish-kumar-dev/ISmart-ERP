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

    //public class GRNReport 
    //{
    //    public string ItemCode { get; set; }
    //    public int ItemQty { get; set; }
    //    public double ItemWeight { get; set; }

    //}

    public partial class FrmSCDCVsGRNReport : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmSCDCVsGRNReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (CmbType.Text == "SubContractor Dc Vs Grn Report")
                    {
                        switch (_strOpt)
                        {
                            case "Location":
                                string str = "select distinct a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                break;

                            case "SubContractor":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str1 = "select distinct SubContCode,SubContName from Tbl_SCDcHd a,Tbl_SCDcDt b where a.DesMemoNo=b.DesMemoNo and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtDCNo.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDCNo.Text + "'";
                                    }
                                    if (TxtRetItemCode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtRetItemCode.Text + "'";
                                    }
                                    SW.SWComSearch(str1, "SubContractor", "a.SubContCode", "a.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;

                            case "DC":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str2 = "select distinct a.DesMemoNo,a.DesMemoDate from Tbl_SCDcHd a,Tbl_SCDcDt b where a.DesMemoNo=b.DesMemoNo and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtSCName.Text != "")
                                    {
                                        str2 = str2 + "and" + " " + "a.SubContName=" + "'" + TxtSCName.Text + "'";
                                    }
                                    if (TxtRetItemCode.Text != "")
                                    {
                                        str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + TxtRetItemCode.Text + "'";
                                    }
                                    SW.SWComSearch(str2, "DC", "a.DesMemoNo", "a.DesMemoDate", this, "where", "DC No", "DC Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;

                            case "RetItemCode":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str3 = "select distinct b.ItemCode,b.ItemName,c.CustomerPartNo from Tbl_SCDcHd a,Tbl_SCDcDt b,ViwItemAllDetails c where b.ItemCode=c.ItemCode and a.DesMemoNo=b.DesMemoNo and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtSCName.Text != "")
                                    {
                                        str3 = str3 + "and" + " " + "a.SubContName=" + "'" + TxtSCName.Text + "'";
                                    }
                                    if (TxtDCNo.Text != "")
                                    {
                                        str3 = str3 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDCNo.Text + "'";
                                    }
                                    SW.SWComSearch(str3, "RetItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;



                        }
                    }
                    else if (CmbType.Text == "Production  Dc Vs Grn Report")
                    {
                        switch (_strOpt)
                        {
                            case "Location":
                                string str = "select distinct a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.DCType='Warehouse' and a.DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                break;

                            case "SubContractor":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str1 = "select distinct SubContCode,SubContName from Tbl_SCDcHd a,Tbl_SCDcDt b where a.DesMemoNo=b.DesMemoNo  and a.DCType='Warehouse' and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtDCNo.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDCNo.Text + "'";
                                    }
                                    if (TxtRetItemCode.Text != "")
                                    {
                                        str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtRetItemCode.Text + "'";
                                    }
                                    SW.SWComSearch(str1, "SubContractor", "a.SubContCode", "a.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;

                            case "DC":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str2 = "select distinct a.DesMemoNo,a.DesMemoDate from Tbl_SCDcHd a,Tbl_SCDcDt b where a.DesMemoNo=b.DesMemoNo  and a.DCType='Warehouse' and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtSCName.Text != "")
                                    {
                                        str2 = str2 + "and" + " " + "a.SubContName=" + "'" + TxtSCName.Text + "'";
                                    }
                                    if (TxtRetItemCode.Text != "")
                                    {
                                        str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + TxtRetItemCode.Text + "'";
                                    }
                                    SW.SWComSearch(str2, "DC", "a.DesMemoNo", "a.DesMemoDate", this, "where", "DC No", "DC Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;

                            case "RetItemCode":
                                if (TxtLocationCode.Text != "")
                                {
                                    string str3 = "select distinct b.ItemCode,b.ItemName,c.CustomerPartNo from Tbl_SCDcHd a,Tbl_SCDcDt b,ViwItemAllDetails c where b.ItemCode=c.ItemCode and a.DesMemoNo=b.DesMemoNo  and a.DCType='Warehouse' and LocationCode='" + TxtLocationCode.Text + "' and DesMemoDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                    if (TxtSCName.Text != "")
                                    {
                                        str3 = str3 + "and" + " " + "a.SubContName=" + "'" + TxtSCName.Text + "'";
                                    }
                                    if (TxtDCNo.Text != "")
                                    {
                                        str3 = str3 + "and" + " " + "a.DesMemoNo=" + "'" + TxtDCNo.Text + "'";
                                    }
                                    SW.SWComSearch(str3, "RetItemCode", "b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Location");
                                }
                                break;



                        }
                    }
                }
                else
                {

                    MessageBox.Show("Type should not be empty", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        break;

                    case "SubContractor":
                        TxtSCCode.Text = FrmView.listvar;
                        TxtSCName.Text = FrmView.ListSubVar;
                        break;

                    case "DC":
                        TxtDCNo.Text = FrmView.listvar;
                        break;

                    case "RetItemCode":
                        TxtRetItemCode.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport2()
        {
            try
            {
                // GrdInv.Rows.Count = 0;
                GrdInv.Cols.Count = 14;
                GrdInv.Rows.Count = 3;
                GrdInv.Rows.Fixed = 3;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectSCReport(TxtLocationCode.Text, TxtSCName.Text, TxtDCNo.Text, TxtRetItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "ProductionDetailed");

                if (dtM.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;

                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    int m = 0;
                    for (int k = 1; k < 14; k++)
                    {
                        GrdInv[m, k] = SW.strCompanyName + "-" + SW.SWDateNow().ToString("dd/MM/yyyy");
                        GrdInv[1, k] = "Production DC Vs Grn Summary";
                    }
                    //int j = 0;
                    GrdInv[2, 0] = "DC No";
                    GrdInv[2, 1] = "DC Date";
                    GrdInv[2, 2] = "SubContractor Code";
                    GrdInv[2, 3] = "SubContractor Name";
                    GrdInv[2, 4] = "Customer Part No";
                    GrdInv[2, 5] = "Issue Item Code";
                    GrdInv[2, 6] = "Issue Item Name";
                    GrdInv[2, 7] = "Issue Qty";
                    //GrdInv[2, 8] = "Issue Weight";
                    //GrdInv[2, 9] = "ReqItem Code";
                    //GrdInv[2, 10] = "Req Qty";
                    //GrdInv[2, 11] = "Req Weight";
                    //GrdInv[2, 12] = "UOM";
                    GrdInv[2, 8] = "GRN No";
                    GrdInv[2, 9] = "GRN Date";
                    GrdInv[2, 10] = "Return Item Code";
                    GrdInv[2, 11] = "Issue Item Code";
                    GrdInv[2, 12] = "Received Qty";//11
                    //GrdInv[2, 17] = "Received Weight";//11
                    GrdInv[2, 13] = "Pending Qty";//12
                    //GrdInv[2, 13] = "Pending Weight";//12
                    //GrdInv[2, 20] = "Expected Quantity";//13
                    //GrdInv[2, 21] = "Due Date";//14
                    //GrdInv[2, 22] = "Item Code";

                    int j = 0;
                    String Sdcno = "";
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows.Add();
                        if (Sdcno != dtM.Rows[j]["DesMemoNo"].ToString() && (i != 1))
                            GrdInv.Rows.Add();
                        Sdcno = dtM.Rows[j]["DesMemoNo"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 0] = dtM.Rows[j]["DesMemoNo"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 1] = Convert.ToDateTime(dtM.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows.Count - 1, 2] = dtM.Rows[j]["SubContCode"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 3] = dtM.Rows[j]["SubContName"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 4] = dtM.Rows[j]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 5] = dtM.Rows[j]["ItemCode"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 6] = dtM.Rows[j]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 7] = dtM.Rows[j]["POQuantity"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 8] = dtM.Rows[j]["ProductionGrnNo"].ToString();

                        GrdInv[GrdInv.Rows.Count - 1, 9] = dtM.Rows[j]["ProductionGrnDate"].ToString();

                        GrdInv[GrdInv.Rows.Count - 1, 10] = dtM.Rows[j]["ReturnItemCode"].ToString();

                        GrdInv[GrdInv.Rows.Count - 1, 11] = dtM.Rows[j]["IssueItemCode"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 12] = dtM.Rows[j]["NeedQty"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 13] = dtM.Rows[j]["balance"].ToString();
                        j++;

                    }
                    GrdInv.Rows[0].AllowMerging = true;
                    GrdInv.Rows[1].AllowMerging = true;

                    /*for (int k = 13; k < GrdInv.Cols.Count; k++)
                    {
                        GrdInv.Cols[k].AllowMerging = true;
                    }*/
                    GrdInv.Cols[2].AllowMerging = true;
                    GrdInv.Cols[3].AllowMerging = true;
                    GrdInv.Cols[5].AllowMerging = true;
                    GrdInv.Cols[6].AllowMerging = true;
                    GrdInv.Cols[7].AllowMerging = true;
                    GrdInv.Cols[8].AllowMerging = true;
                    GrdInv.Cols[9].AllowMerging = true;
                    GrdInv.Cols[10].AllowMerging = true;
                    GrdInv.Cols[11].AllowMerging = true;
                    //GrdInv.Cols[18].AllowMerging = true;
                    // GrdInv.Rows[1].Visible = false;
                    GrdInv.AutoSizeCols();
                    //GrdInv.Cols[20].Visible = false;
                    //GrdInv.Cols[21].Visible = false;
                    //GrdInv.Cols[13].AllowMerging = true;
                    //GrdInv.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                   // GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 7, "Total Qty");
                    GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total Qty");
                   // GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 13, "Total Qty");
                    
               


                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport1()
        {
            try
            {
               // GrdInv.Rows.Count = 0;
                GrdInv.Cols.Count = 24;
                GrdInv.Rows.Count = 3;
                GrdInv.Rows.Fixed = 3;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectSCReport(TxtLocationCode.Text, TxtSCName.Text, TxtDCNo.Text,TxtRetItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "Detailed");

                if (dtM.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;

                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    //GrdInv.Cols[4].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[6].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[8].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[9].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

                    //GrdInv.Cols[10].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[11].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[12].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
                    //GrdInv.Cols[13].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

                  


                  
                    int m = 0;
                    for (int k = 1; k < 14; k++)
                    {
                        GrdInv[m, k] = SW.strCompanyName + "-" + SW.SWDateNow().ToString("dd/MM/yyyy");
                        GrdInv[1, k] = "SubContractor DC Vs Grn Summary";
                    }
                    //int j = 0;
                    GrdInv[2, 0] = "DC No";
                    GrdInv[2, 1] = "DC Date";
                    GrdInv[2, 2] = "SubContractor Code";
                    GrdInv[2, 3] = "SubContractor Name";
                    GrdInv[2, 4] = "Customer Part No";
                    GrdInv[2, 5] = "Issue Item Code";
                    GrdInv[2, 6] = "Issue Item Name";
                    GrdInv[2, 7] = "Issue Qty";
                    GrdInv[2, 8] = "Issue Weight";
                    GrdInv[2, 9] = "ReqItem Code";
                    GrdInv[2, 10] = "ReqItem Name";
                    GrdInv[2, 11] = "Req Qty";
                    GrdInv[2, 12] = "Req Weight";
                    GrdInv[2, 13] = "UOM";
                    GrdInv[2, 14] = "GRN No";
                    GrdInv[2, 15] = "GRN Date";
                    GrdInv[2, 16] = "Return Item Code";
                    GrdInv[2, 17] = "Received Qty";//11
                    GrdInv[2, 18] = "Received Weight";//11
                    GrdInv[2, 19] = "Pending Qty";//12
                    GrdInv[2, 20] = "Pending Weight";//12
                    GrdInv[2, 21] = "Expected Quantity";//13
                    GrdInv[2, 22] = "Due Date";//14
                    GrdInv[2, 23] = "Item Code";

                    int j = 0;
                   String Sdcno = "";
                  // int firstrec = 0;


                   double itemqty;
                   double itemweight;
                   itemqty = 0;
                   itemweight = 0;
                   string issueitemname = string.Empty;
                   string oldissueitemname = string.Empty;

                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows.Add();
                        if (Sdcno != dtM.Rows[j]["DesMemoNo"].ToString() && (i != 1))
                            GrdInv.Rows.Add();

                        Sdcno = dtM.Rows[j]["DesMemoNo"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 0] = dtM.Rows[j]["DesMemoNo"].ToString();
                        if (Convert.ToString(dtM.Rows[j]["DesMemoDate"]) == "" || Convert.ToString(dtM.Rows[j]["DesMemoDate"]) == "01/01/1900 00:00:00")
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 1] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 1] = Convert.ToDateTime(dtM.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                        }
                        //GrdInv[GrdInv.Rows.Count - 1, 1] = Convert.ToDateTime(dtM.Rows[j]["DesMemoDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows.Count - 1, 2] = dtM.Rows[j]["SubContCode"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 3] = dtM.Rows[j]["SubContName"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 4] = dtM.Rows[j]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 5] = dtM.Rows[j]["IssueItemCode"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 6] = dtM.Rows[j]["IssueItemName"].ToString();

                        issueitemname = dtM.Rows[j]["IssueItemName"].ToString();
                        
                        //objnew = new GRNReport();
                        //objnew.ItemCode = dtM.Rows[j]["IssueItemCode"].ToString();
                       
                        


                        //if ((dtM.Rows[j]["DesMemoNo"].ToString() == "Total") && (j == dtM.Rows.Count-1 ))
                        //{
                        //    GrdInv[GrdInv.Rows.Count-1, 7] = dtM.Rows[j-1]["IssueQuantity"].ToString();
                        // //  GrdInv[GrdInv.Rows.Count-2, 7] = "ss";
                        //  //  GrdInv[GrdInv.Rows.Count -1, 7] = "bb";
                        //}
                        //else
                        //{
                        //   GrdInv[GrdInv.Rows.Count - 1, 7] = dtM.Rows[j]["IssueQuantity"].ToString();
                        //}
                        GrdInv[GrdInv.Rows.Count - 1, 7] = dtM.Rows[j]["IssueQuantity"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 8] = dtM.Rows[j]["IssueWeight"].ToString();
                        if (issueitemname != oldissueitemname)
                        {
                            itemqty = itemqty + Convert.ToDouble(dtM.Rows[j]["IssueQuantity"].ToString());
                            itemweight = itemweight + Convert.ToDouble(dtM.Rows[j]["IssueWeight"].ToString());
                            oldissueitemname = issueitemname;
                        }
                        //if (issueitemname != oldissueitemname)
                        //{
                            
                        //    oldissueitemname = issueitemname;
                        //}
                        //itemweight = itemweight + Convert.ToDouble(dtM.Rows[j]["IssueWeight"].ToString());

                        GrdInv[GrdInv.Rows.Count - 1, 9] = dtM.Rows[j]["ReqItem"].ToString();
                        if (Convert.ToString(dtM.Rows[j]["ReqItem"]) == "")
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 10] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 10] = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", dtM.Rows[j]["ReqItem"].ToString());
                        }
                       
                         //string reqfirstitemcode = "";
                         //int codeamtappy = 0;
                         //reqfirstitemcode = dtM.Rows[firstrec]["RetItemCode"].ToString();
                         //if (firstrec == 0)
                         //{
                         //    codeamtappy = 0;
                         //    firstrec = j;
                         //}
                         //else
                         //{
                         //    if (reqfirstitemcode == dt.Rows[j]["RetItemCode"].ToString())
                         //    {
                         //        codeamtappy = 1;
                         //    }
                         //    else
                         //    {
                         //        reqfirstitemcode = dt.Rows[j]["RetItemCode"].ToString();
                         //        codeamtappy = 0;
                         //    }
                         //}

                       //if (codeamtappy == 0)
                       //{
                           GrdInv[GrdInv.Rows.Count - 1, 11] = dtM.Rows[j]["ReqQty"].ToString();
                       //}
                       //else
                       //{
                       //    GrdInv[GrdInv.Rows.Count - 1, 11] = 0;
                       //}
                        GrdInv[GrdInv.Rows.Count - 1, 12] = dtM.Rows[j]["ReqWet"].ToString();


                        GrdInv[GrdInv.Rows.Count - 1, 13] = dtM.Rows[j]["Uom"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 14] = dtM.Rows[j]["SCGrnNo"].ToString();
                        //GrdInv[i, 10] = Convert.ToDateTime(dtM.Rows[j]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        if (Convert.ToString(dtM.Rows[j]["SCGrnDate"]) == "" || Convert.ToString(dtM.Rows[j]["SCGrnDate"]) == "01/01/1900 00:00:00")
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 15] = "";
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows.Count - 1, 15] = (Convert.ToDateTime(dtM.Rows[j]["SCGrnDate"]).ToString("dd/MM/yyyy")).ToString();
                        }
                        GrdInv[GrdInv.Rows.Count - 1, 16] = dtM.Rows[j]["RetItemCode"].ToString();
                        //if ((dtM.Rows[j]["DesMemoNo"].ToString() == "Total") && (j==dtM.Rows.Count-1) )
                        //{
                        //    GrdInv[GrdInv.Rows.Count - 2, 17] = dtM.Rows[j]["ReceivedQty"].ToString();
                        //}
                        //else
                        //{
                        //    GrdInv[GrdInv.Rows.Count - 1, 17] = dtM.Rows[j]["ReceivedQty"].ToString();
                        //}
                        GrdInv[GrdInv.Rows.Count - 1, 17] = dtM.Rows[j]["ReceivedQty"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 18] = dtM.Rows[j]["ReceivedWeight"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 19] = dtM.Rows[j]["PendingQty"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 20] = dtM.Rows[j]["PendingWeight"].ToString();
                        //if ((dtM.Rows[j]["DesMemoNo"].ToString() == "Total") && (j == dtM.Rows.Count - 1))
                        //{
                        //    GrdInv[GrdInv.Rows.Count - 2, 18] = dtM.Rows[j]["ReceivedWeight"].ToString();
                        //}
                        //else
                        //{
                        //    GrdInv[GrdInv.Rows.Count - 1, 18] = dtM.Rows[j]["ReceivedWeight"].ToString();
                        //}
                     
                        GrdInv[GrdInv.Rows.Count - 1, 21] = dtM.Rows[j]["ex"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 22] = dtM.Rows[j]["DueDate"].ToString();
                        GrdInv[GrdInv.Rows.Count - 1, 23] = dtM.Rows[j]["ItemCode"].ToString();  
                        j++;
                       
                    }
                    GrdInv.Rows[0].AllowMerging = true;
                    GrdInv.Rows[1].AllowMerging = true;
                     
                    /*for (int k = 13; k < GrdInv.Cols.Count; k++)
                    {
                        GrdInv.Cols[k].AllowMerging = true;
                    }*/
                    GrdInv.Cols[2].AllowMerging = true;
                    GrdInv.Cols[3].AllowMerging = true;
                    GrdInv.Cols[5].AllowMerging = true;
                    GrdInv.Cols[6].AllowMerging = true;
                    GrdInv.Cols[7].AllowMerging = true;
                    GrdInv.Cols[8].AllowMerging = true;
                   // GrdInv.Cols[11].AllowMerging = true;
                    //GrdInv.Cols[19].AllowMerging = true;
                    //if (dtM.Rows.Count > 2)
                    //{
                       GrdInv.Cols[10].AllowMerging = true;
                       GrdInv.Cols[11].AllowMerging = true;
                       GrdInv.Cols[12].AllowMerging = true;
                    //    GrdInv.Cols[19].AllowMerging = true;
                    //}
                    //else
                    //{
                    //    GrdInv.Cols[7].AllowMerging = false ;
                    //    GrdInv.Cols[8].AllowMerging = false;
                    //    GrdInv.Cols[11].AllowMerging = false;
                    //    GrdInv.Cols[19].AllowMerging = false;
                    //}
                    GrdInv.Cols[9].AllowMerging = true;
                    
                    GrdInv.Cols[13].AllowMerging = true;
                    //GrdInv.Cols[19].AllowMerging = true;
                   // GrdInv.Rows[1].Visible = false;
                    GrdInv.AutoSizeCols();
                    GrdInv.Cols[21].Visible = false;
                    GrdInv.Cols[22].Visible = false;
                    //GrdInv.Cols[13].AllowMerging = true;
                    //GrdInv.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;

                    

                    //GrdInv.Subtotal(itemqty, 0, -1, 7, "Total Qty");
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Total Qty");
                   // GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Total Qty");
                   // GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total Qty");
                    GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 17, "Total Qty");
                    GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 18, "Total Qty");
                    GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 19, "Total Qty");
                    GrdInv.Subtotal(AggregateEnum.Sum, 0, -1, 20, "Total Qty");
                   // GrdInv.Rows.Add();
                   // GrdInv[GrdInv.Rows.Count - 1, 7] = itemqty.ToString();
                   // GrdInv[GrdInv.Rows.Count - 1, 8] = itemweight.ToString();

                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 7);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 8);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 11);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 12);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 17);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 18);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 19);
                    //GrdInv.Subtotal(AggregateEnum.Sum, 0, 3, 20);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "SubContractor Dc Vs Grn Report")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        LoadReport1();
                    }
                    else
                    {
                        MessageBox.Show("Select Location");
                    }
                }
                else
                {
                    if (TxtLocationCode.Text != "")
                    {
                        LoadReport2();
                    }
                    else
                    {
                        MessageBox.Show("Select Location");
                    }
                }
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                return;
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblLocHelp.Visible = true;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblLocHelp.Visible = false;
        }

        private void FrmStockTransferInReport_Load(object sender, EventArgs e)
        {           
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW1.ValidateLeafYear(TxtTo) == false)
                {
                    SW1.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void FrmStockTransferInReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtDCNo.Clear();
            TxtSCName.Clear();
            TxtRetItemCode.Clear();
            TxtFrom.Clear();
            TxtSCCode.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            GrdInv.Cols.Count = 12;
            GrdInv.Rows.Count = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            //PrintDocument pd = GrdInv.PrintParameters.PrintDocument;
            //pd.DefaultPageSettings.Landscape  = true;
            //Margins m = pd.DefaultPageSettings.Margins;
            //m.Left = 25;
            //m.Right = 25;
            //m.Top = 25;
            //m.Bottom = 25;
            //GrdInv.PrintGrid("Subtotals",
            //    PrintGridFlags.ShowPreviewDialog |
            //    PrintGridFlags.FitToPage );

            DateTime stdate = Convert.ToDateTime(TxtFrom .Text);
            DateTime enddate = Convert.ToDateTime(TxtTo.Text);
            String strFormula = ("{Tbl_Scdchd.DesMemoDate} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_Scdchd.DesMemoDate}  <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");

            if (TxtDCNo.Text != "")
            {
            strFormula=strFormula+"  and  {Tbl_ScStock.dcno} ='"+TxtDCNo.Text+"'";
            }
            if (TxtSCCode.Text != "")
            {
                strFormula = strFormula + "  and  {Tbl_ScStock.SCCode} ='" + TxtSCCode.Text+"'";
            }
            FrmRptView frmrep = new FrmRptView("Reports\\SCDCVsGRNReport.rpt", strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
                frmrep.BringToFront();
            

        }

        private void TxtSCName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubContractor");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
            FrmV.Show(this);
        }

        private void TxtSCName_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtSCName_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDCNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DC");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
            FrmV.Show(this);
        }

        private void TxtDCNo_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtDCNo_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
        }

        private void TxtDCNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("DC");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DC");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtRetItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RetItemCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
            FrmV.Show(this);
        }

        private void TxtRetItemCode_Enter(object sender, EventArgs e)
        {
            LblRetItemHelp.Visible = true;
        }

        private void TxtRetItemCode_Leave(object sender, EventArgs e)
        {
            LblRetItemHelp.Visible = false;
        }

        private void TxtRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RetItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtRetItemCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RetItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCVsGRNReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        
    }
}
