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
    public partial class FrmSTInOutReport : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmSTInOutReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        string str = "select distinct LocationCode,LocationName from Tbl_Location where 1=1";
                        SW.SWComSearch(str, "Location", " LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                         case "SubContractor":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,A.LocationName FROM  Tbl_Location A where  A.LocationCode <> '" + TxtLocationCode.Text + "'", "SubContractor", "A.LocationCode", "A.LocationName", this, "where", "Branch Code", "Branch Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCard":

                        
                string Srevflag = "";
                if (Summary.Checked == true)
                {
                    Srevflag = "1";
                }
                else
                {
                    Srevflag = "0";
                }


                if (Srevflag == "1")
                {
                    if (comboBox1.Text == "StoreTransfer Inward")
                    {
                        if (TxtLocationCode.Text != "")
                        {

                            string str1 = "select distinct  a.JobCardNo,a.JobCardDate,a.RetItemCode,a.RecQuantity,a.customerpartno  from stinwadjob a where a.LocationCode='" + TxtLocationCode.Text + "'   ";

                            //if (TxtLocationCode.Text != "")
                            //{
                            //    str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";

                            //}


                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.RetItemCode=" + "'" + TxtItemCode.Text + "'";

                            }

                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.STInwardDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ";
                            }


                            SW.SWComSearch(str1, "JobCard", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.RetItemCode", "Item Code ", "a.RecQuantity", "JobCard Qty", "a.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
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

                            string str1 = "select distinct  a.JobCardNo,a.JobCardDate,a.ItemCode,a.POQuantity,a.customerpartno  from stoutwadjob a where a.LocationCode='" + TxtLocationCode.Text + "'   ";

                            if (TxtSubConCode.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.BranchCode =" + "'" + TxtSubConCode.Text + "'";

                            }


                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";

                            }

                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.OutwardDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ";
                            }


                            SW.SWComSearch(str1, "JobCard", " a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.ItemCode", "Item Code ", "a.POQuantity", "JobCard Qty", "a.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
                    }

                }

                else
                {

                    if (CmbProcessType.Text == "ST&Process")
                    {
                        if (TxtLocationCode.Text != "")
                        {

                            string str1 = "select distinct a.JobCardNo,a.JobCardDate,a.ParentCode,a.JobCardQty,a.CustomerPartNo from stprocessinwadjob a where a.LocationCode='" + TxtLocationCode.Text + "'   ";

                            //if (TxtLocationCode.Text != "")
                            //{
                            //    str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";

                            //}


                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.issueItemCode=" + "'" + TxtItemCode.Text + "'";

                            }

                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                str1 = str1 + " " + "and" + " " + "a.OutwardDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ";
                            }


                            SW.SWComSearch(str1, "JobCard", " a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.ParentCode", "Parent Code ", "a.JobCardQty", "JobCard Qty", "a.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
                    }


                    else
                    {

                        if (CmbStockType.Text == "")
                        {

                            MessageBox.Show("Select StockType");
                            return;
                        }



                        else if (CmbStockType.Text != "Item Stock")
                        {

                            if (TxtLocationCode.Text != "")
                            {



                                string str1 = "  select distinct a.JobCardNo,a.JobCardDate,a.ParentCode,a.JobCardQty,b.CustomerPartNo from ViwJobCard a inner join ViwSTInOutPart  b on a.JobCardNo=b.JobCardNo where b.LocationCode='" + TxtLocationCode.Text + "'   ";

                                if (CmbStockType.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "b.StockType=" + "'" + CmbStockType.Text + "'";

                                }
                                if (TxtJobCardNo.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";

                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";

                                }

                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "b.OutwardDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ";
                                }


                                SW.SWComSearch(str1, "JobCard", " a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.ParentCode", "Parent Code ", "a.JobCardQty", "JobCard Qty", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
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

                                string str1 = "select distinct a.JobCardNo,a.JobCardDate,a.ParentCode,a.JobCardQty,a.CustomerPartNo from stprocessoutwaditem a where a.LocationCode='" + TxtLocationCode.Text + "'   ";

                                //if (TxtLocationCode.Text != "")
                                //{
                                //    str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";

                                //}
                                if (TxtJobCardNo.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";

                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.issueItemCode=" + "'" + TxtItemCode.Text + "'";

                                }

                                if (TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    str1 = str1 + " " + "and" + " " + "a.OutwardDate  BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ";
                                }


                                SW.SWComSearch(str1, "JobCard", " a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.ParentCode", "Parent Code ", "a.JobCardQty", "JobCard Qty", "a.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
                            }




                            else
                            {
                                MessageBox.Show("Select Location");
                            }
                        }

                    }
                }
                        break;

                    case "Item":


                        

                string Srevflag1 = "";
                if (Summary.Checked == true)
                {
                    Srevflag1 = "1";
                }
                else
                {
                    Srevflag1 = "0";
                }


                if (Srevflag1 == "1")
                {
                    if (comboBox1.Text == "StoreTransfer Inward")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            string str2 = "select distinct a.RetItemCode,a.RetItemName,a.CustomerPartNo,a.JobCardNo from storetransferin a where a.LocationCode='" + TxtLocationCode.Text + "' and a.STInwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                            if (TxtJobCardNo.Text != "")
                            {
                                str2 = str2 + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";

                            }

                            SW.SWComSearch(str2, "Item", " a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "a.CustomerPartNo", "CustomerPartNo", "a.JobCardNo", "JobCardNo", "", "", "", "", "", "", "", 0, "");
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
                            string str2 = "select distinct a.ItemCode,a.ItemName,a.CustomerPartNo,a.JobCardNo from storetransferiout a where a.LocationCode='" + TxtLocationCode.Text + "' and a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                            if (TxtJobCardNo.Text != "")
                            {
                                str2 = str2 + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";

                            }

                            SW.SWComSearch(str2, "Item", " a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.CustomerPartNo", "CustomerPartNo", "a.JobCardNo", "JobCardNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }

                    }
                }

                else
                {


                    if (CmbProcessType.Text == "ST&Process")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            string str2 = "select distinct a.ItemCode,a.ItemName,CustomerPartNo,a.JobCardNo from ViwSTInOutItem2 a where a.LocationCode='" + TxtLocationCode.Text + "' and a.OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                            if (TxtJobCardNo.Text != "")
                            {
                                str2 = str2 + " " + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";

                            }

                            SW.SWComSearch(str2, "Item", " a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                            if (CmbStockType.Text == "Item Stock")
                            {
                                string str2 = "select distinct ItemCode,ItemName,CustomerPartNo from ViwSTInOutItem where LocationCode='" + TxtLocationCode.Text + "' and StockType='" + CmbStockType.Text + "' and OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                // string str2 = "select distinct a.ItemCode,a.ItemName from ViwItemAllDetails a,ViwJobCard b  where a.itemcode=b.itemcode  ";
                                SW.SWComSearch(str2, "Item", " ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                string str2 = "select distinct ItemCode,ItemName,CustomerPartNo from ViwStInOutStockCall  a where LocationCode='" + TxtLocationCode.Text + "' and StockType='" + CmbStockType.Text + "' and OutwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                                // string str2 = "select distinct a.ItemCode,a.ItemName from ViwItemAllDetails a,ViwJobCard b  where a.itemcode=b.itemcode  ";
                                if (TxtJobCardNo.Text != "")
                                {
                                    str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                                }
                                SW.SWComSearch(str2, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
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
                        TxtSubConCode.Text = FrmView.listvar;
                        TxtSubConName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport1()
        {
            try
            {


                string Srevflag = "";
                if (Summary.Checked == true)
                {
                    Srevflag = "1";
                }
                else
                {
                    Srevflag = "0";
                }


                if (Srevflag == "1")
                {

                    if (comboBox1.Text == "")
                    {
                        MessageBox.Show("Select Summary Type");
                        return;
                    }


                    else    if (comboBox1.Text == "StoreTransfer Inward")
                    {
                        GrdInv.Cols.Count = 8;
                        GrdInv.Rows.Count = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtM1 = new DataTable();
                        DataTable dtM2 = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        Double In = 0.00, Out = 0.00, Pend = 0.00;
                        dtM = Bl.SelectSTInOutReport(TxtLocationCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "STIn", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                        if (dtM.Rows.Count > 0)
                        {
                            GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                            GrdInv.Tree.Column = 0;

                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;


                            GrdInv[0, 0] = "Inward No";
                            GrdInv[0, 1] = "Inward Date";
                            GrdInv[0, 2] = "JobCard No";
                            GrdInv[0, 3] = "Item Code";
                            GrdInv[0, 4] = "Item Name";
                            GrdInv[0, 5] = "Inward Qty";
                            GrdInv[0, 6] = "CustomerPartNo";

                            GrdInv[0, 7] = "FromLocation";
                            //GrdInv[0, 8] = "ToLocation";

                            int j = 0;
                            for (int i = 1; i <= dtM.Rows.Count; i++)
                            {
                                GrdInv.Rows.Add();
                                GrdInv[i, 0] = dtM.Rows[j]["STInwardNo"].ToString();
                                GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["STInwardDate"]).ToString("dd/MM/yyyy");
                                GrdInv[i, 2] = dtM.Rows[j]["JobCardNo"].ToString();
                                GrdInv[i, 3] = dtM.Rows[j]["RetItemCode"].ToString();
                                GrdInv[i, 4] = dtM.Rows[j]["RetItemName"].ToString();
                                GrdInv[i, 5] = dtM.Rows[j]["RecQuantity"];

                                GrdInv[i, 6] = dtM.Rows[j]["customerpartno"].ToString();

                                GrdInv[i, 7] = dtM.Rows[j]["FromLocation"].ToString();
                                //GrdInv[i, 8] = dtM.Rows[j]["ToLocation"].ToString();
                                j++;
                            }
                            GrdInv.AutoSizeCols();
                            GrdInv.Rows[0].AllowMerging = true;
                            GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 4; c < 6; c++)
                            {
                               
                                    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                                
                            }
                            GrdInv.AutoSizeCols();
                        }
                       
                    }

                    else
                    {
                        GrdInv.Cols.Count = 8;
                        GrdInv.Rows.Count = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtM1 = new DataTable();
                        DataTable dtM2 = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        Double In = 0.00, Out = 0.00, Pend = 0.00;
                        dtM = Bl.SelectSTInOutReport(TxtLocationCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "STOut", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                        if (dtM.Rows.Count > 0)
                        {
                            GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                            GrdInv.Tree.Column = 0;

                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;


                            GrdInv[0, 0] = "OutWard No";
                            GrdInv[0, 1] = "OutWard Date";
                            GrdInv[0, 2] = "JobCard No";
                            GrdInv[0, 3] = "Item Code";
                            GrdInv[0, 4] = "Item Name";
                            GrdInv[0, 5] = "OutWard Qty";
                            GrdInv[0, 6] = "CustomerPartNo";
                            GrdInv[0, 7] = "ToLocationcode";
                           // GrdInv[0, 8] = "Locationcode";
                            

                            int j = 0;
                            for (int i = 1; i <= dtM.Rows.Count; i++)
                            {
                                GrdInv.Rows.Add();
                                GrdInv[i, 0] = dtM.Rows[j]["OutwardNo"].ToString();
                                GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["OutwardDate"]).ToString("dd/MM/yyyy");
                                GrdInv[i, 2] = dtM.Rows[j]["JobCardNo"].ToString();
                                GrdInv[i, 3] = dtM.Rows[j]["ItemCode"].ToString();
                                GrdInv[i, 4] = dtM.Rows[j]["ItemName"].ToString();
                                GrdInv[i, 5] = dtM.Rows[j]["POQuantity"];
                                GrdInv[i, 6] = dtM.Rows[j]["customerpartno"].ToString();
                                GrdInv[i, 7] = dtM.Rows[j]["BranchCode"].ToString();

                               // GrdInv[i, 8] = dtM.Rows[j]["locationcode"].ToString();
                               

                                j++;
                            }
                            GrdInv.AutoSizeCols();
                            GrdInv.Rows[0].AllowMerging = true;
                            GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 4; c < 6; c++)
                            {

                                GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;

                            }
                            GrdInv.AutoSizeCols();
                        }
                    }

                }

                else
                {

                    if (CmbProcessType.Text == "ST&Process")
                    {
                        GrdInv.Cols.Count = 11;
                        GrdInv.Rows.Count = 1;
                        DataTable dtM = new DataTable();
                        DataTable dtM1 = new DataTable();
                        DataTable dtM2 = new DataTable();
                        DataTable dtL1 = new DataTable();
                        DataTable dtL2 = new DataTable();
                        Double In = 0.00, Out = 0.00, Pend = 0.00;
                        dtM = Bl.SelectSTInOutReport(TxtLocationCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "STProcess", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                        if (dtM.Rows.Count > 0)
                        {
                            GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                            GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                            GrdInv.Tree.Column = 0;

                            GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdInv.AllowDragging = AllowDraggingEnum.Both;
                            GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                            GrdInv[0, 0] = "Outward No";
                            GrdInv[0, 1] = "Outward Date";
                            GrdInv[0, 2] = "JobCard No";
                            GrdInv[0, 3] = "Item Code";
                            GrdInv[0, 4] = "Item Name";
                            GrdInv[0, 5] = "Outward Qty";
                            GrdInv[0, 6] = "Inward No";
                            GrdInv[0, 7] = "Inward Date";
                            GrdInv[0, 8] = "Inward Qty";
                            GrdInv[0, 9] = "Pending Qty";
                            GrdInv[0, 10] = "CustomerPartNo";

                            int j = 0;
                            for (int i = 1; i <= dtM.Rows.Count; i++)
                            {
                                GrdInv.Rows.Add();
                                GrdInv[i, 0] = dtM.Rows[j]["OutwardNo"].ToString();
                                GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["OutwardDate"]).ToString("dd/MM/yyyy");
                                GrdInv[i, 2] = dtM.Rows[j]["JobCardNo"].ToString();
                                GrdInv[i, 3] = dtM.Rows[j]["IssueItemCode"].ToString();
                                GrdInv[i, 4] = dtM.Rows[j]["IssueItemName"].ToString();
                                GrdInv[i, 5] = dtM.Rows[j]["IssueQuantity"];
                                In = In + Convert.ToDouble(GrdInv[i, 5]);
                                GrdInv[i, 6] = dtM.Rows[j]["STInwardNo"].ToString();
                                if (Convert.ToString(dtM.Rows[j]["STInwardNo"]) == "")
                                {
                                    GrdInv[i, 7] = "";
                                }
                                else
                                {
                                    GrdInv[i, 7] = Convert.ToDateTime(dtM.Rows[j]["STInwardDate"]).ToString("dd/MM/yyyy");
                                }
                                GrdInv[i, 8] = dtM.Rows[j]["RecQty"];
                                Out = Out + Convert.ToDouble(GrdInv[i, 8]);
                                GrdInv[i, 9] = dtM.Rows[j]["PendingQty"];
                                Pend = Pend + Convert.ToDouble(GrdInv[i, 9]);
                                GrdInv[i, 10] = dtM.Rows[j]["CustomerPartNo"].ToString();
                                j++;
                            }
                            GrdInv.AutoSizeCols();
                            GrdInv.Rows[0].AllowMerging = true;
                            GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 4; c <= 9; c++)
                            {
                                if (c != 6 && c != 7)
                                {
                                    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                                }
                            }
                            GrdInv.AutoSizeCols();
                        }
                        dtM1 = Bl.SelectSTInOutReport("", TxtJobCardNo.Text, "", "", "", "", "SubJobCard", "", "","");
                        if (dtM1.Rows.Count > 0)
                        {
                            for (int m = 0; m < dtM1.Rows.Count; m++)
                            {
                                int rowcount = GrdInv.Rows.Count;
                                dtM2 = Bl.SelectSTInOutReport(TxtLocationCode.Text, dtM1.Rows[m]["SubAssJobCardNo"].ToString(), TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "STProcess", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                                if (dtM2.Rows.Count > 0)
                                {
                                    for (int k = 0; k < dtM2.Rows.Count; k++)
                                    {
                                        GrdInv.Rows.Add();
                                        GrdInv[rowcount - 1, 0] = dtM2.Rows[k]["OutwardNo"].ToString();
                                        GrdInv[rowcount - 1, 1] = Convert.ToDateTime(dtM2.Rows[k]["OutwardDate"]).ToString("dd/MM/yyyy");
                                        GrdInv[rowcount - 1, 2] = dtM2.Rows[k]["JobCardNo"].ToString();
                                        GrdInv[rowcount - 1, 3] = dtM2.Rows[k]["IssueItemCode"].ToString();
                                        GrdInv[rowcount - 1, 4] = dtM2.Rows[k]["IssueItemName"].ToString();
                                        GrdInv[rowcount - 1, 5] = dtM2.Rows[k]["IssueQuantity"];
                                        In = In + Convert.ToDouble(GrdInv[rowcount - 1, 5]);
                                        GrdInv[rowcount - 1, 6] = dtM2.Rows[k]["STInwardNo"].ToString();
                                        if (Convert.ToString(dtM2.Rows[k]["STInwardNo"]) == "")
                                        {
                                            GrdInv[rowcount - 1, 7] = "";
                                        }
                                        else
                                        {
                                            GrdInv[rowcount - 1, 7] = Convert.ToDateTime(dtM2.Rows[k]["STInwardDate"]).ToString("dd/MM/yyyy");
                                        }
                                        GrdInv[rowcount - 1, 8] = dtM2.Rows[k]["RecQty"];
                                        Out = Out + Convert.ToDouble(GrdInv[rowcount - 1, 8]);
                                        GrdInv[rowcount - 1, 9] = dtM2.Rows[k]["PendingQty"];
                                        Pend = Pend + Convert.ToDouble(GrdInv[rowcount - 1, 9]);
                                        GrdInv[rowcount - 1, 10] = dtM2.Rows[k]["CustomerPartNo"];
                                        rowcount++;
                                    }
                                    GrdInv.AutoSizeCols();
                                    GrdInv.Rows[0].AllowMerging = true;
                                    GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                                }
                            }
                            GrdInv.Subtotal(AggregateEnum.Clear);
                            for (int c = 4; c <= 9; c++)
                            {
                                if (c != 6 && c != 7)
                                {
                                    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                                }
                            }
                            GrdInv.AutoSizeCols();
                        }
               
                    }


                    else if (CmbProcessType.Text == "ST")
                    {
                        if (CmbStockType.Text != "")
                        {
                            if (CmbStockType.Text != "Item Stock")
                            {
                                GrdInv.Cols.Count = 11;
                                GrdInv.Rows.Count = 1;
                                DataTable dtM = new DataTable();
                                DataTable dtM1 = new DataTable();
                                DataTable dtM2 = new DataTable();
                                DataTable dtL1 = new DataTable();
                                DataTable dtL2 = new DataTable();
                                Double In = 0.00, Out = 0.00, Pend = 0.00;
                                dtM = Bl.SelectSTInOutReport(TxtLocationCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "ST", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                                if (dtM.Rows.Count > 0)
                                {
                                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                                    GrdInv.Tree.Column = 0;

                                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                                    GrdInv[0, 0] = "Outward No";
                                    GrdInv[0, 1] = "Outward Date";
                                    GrdInv[0, 2] = "JobCard No";
                                    GrdInv[0, 3] = "Item Code";
                                    GrdInv[0, 4] = "Item Name";
                                    GrdInv[0, 5] = "Outward Qty";
                                    GrdInv[0, 6] = "Inward No";
                                    GrdInv[0, 7] = "Inward Date";
                                    GrdInv[0, 8] = "Inward Qty";
                                    GrdInv[0, 9] = "Pending Qty";
                                    GrdInv[0, 10] = "CustomerPartNo";

                                    int j = 0;
                                    for (int i = 1; i <= dtM.Rows.Count; i++)
                                    {
                                        GrdInv.Rows.Add();
                                        GrdInv[i, 0] = dtM.Rows[j]["OutwardNo"].ToString();
                                        GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["OutwardDate"]).ToString("dd/MM/yyyy");
                                        GrdInv[i, 2] = dtM.Rows[j]["JobCardNo"].ToString();
                                        GrdInv[i, 3] = dtM.Rows[j]["ItemCode"].ToString();
                                        GrdInv[i, 4] = dtM.Rows[j]["ItemName"].ToString();
                                        GrdInv[i, 5] = dtM.Rows[j]["POQuantity"];
                                        In = In + Convert.ToDouble(GrdInv[i, 5]);
                                        GrdInv[i, 6] = dtM.Rows[j]["STInwardNo"].ToString();
                                        if (Convert.ToString(dtM.Rows[j]["STInwardNo"]) == "")
                                        {
                                            GrdInv[i, 7] = "";
                                        }
                                        else
                                        {
                                            GrdInv[i, 7] = Convert.ToDateTime(dtM.Rows[j]["STInwardDate"]).ToString("dd/MM/yyyy");
                                        }
                                        GrdInv[i, 8] = dtM.Rows[j]["RecQuantity"];
                                        Out = Out + Convert.ToDouble(GrdInv[i, 8]);
                                        GrdInv[i, 9] = dtM.Rows[j]["PendingQty"];
                                        Pend = Pend + Convert.ToDouble(GrdInv[i, 9]);
                                        GrdInv[i, 10] = dtM.Rows[j]["CustomerPartNo"];
                                        j++;
                                    }
                                    GrdInv.AutoSizeCols();
                                    GrdInv.Rows[0].AllowMerging = true;
                                    GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                                }
                                dtM1 = Bl.SelectSTInOutReport("", TxtJobCardNo.Text, "", "", "", "", "SubJobCard", "", "","");
                                if (dtM1.Rows.Count > 0)
                                {
                                    for (int m = 0; m < dtM1.Rows.Count; m++)
                                    {
                                        int rowcount = GrdInv.Rows.Count;
                                        dtM2 = Bl.SelectSTInOutReport(TxtLocationCode.Text, dtM1.Rows[m]["SubAssJobCardNo"].ToString(), TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "ST", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                                        if (dtM2.Rows.Count > 0)
                                        {
                                            for (int k = 0; k < dtM2.Rows.Count; k++)
                                            {
                                                GrdInv.Rows.Add();
                                                GrdInv[rowcount - 1, 0] = dtM2.Rows[k]["OutwardNo"].ToString();
                                                GrdInv[rowcount - 1, 1] = Convert.ToDateTime(dtM2.Rows[k]["OutwardDate"]).ToString("dd/MM/yyyy");
                                                GrdInv[rowcount - 1, 2] = dtM2.Rows[k]["JobCardNo"].ToString();
                                                GrdInv[rowcount - 1, 3] = dtM2.Rows[k]["ItemCode"].ToString();
                                                GrdInv[rowcount - 1, 4] = dtM2.Rows[k]["ItemName"].ToString();
                                                GrdInv[rowcount - 1, 5] = dtM2.Rows[k]["POQuantity"];
                                                In = In + Convert.ToDouble(GrdInv[rowcount - 1, 5]);
                                                GrdInv[rowcount - 1, 6] = dtM2.Rows[k]["STInwardNo"].ToString();
                                                if (Convert.ToString(dtM2.Rows[k]["STInwardNo"]) == "")
                                                {
                                                    GrdInv[rowcount - 1, 7] = "";
                                                }
                                                else
                                                {
                                                    GrdInv[rowcount - 1, 7] = Convert.ToDateTime(dtM2.Rows[k]["STInwardDate"]).ToString("dd/MM/yyyy");
                                                }
                                                GrdInv[rowcount - 1, 8] = dtM2.Rows[k]["RecQuantity"];
                                                Out = Out + Convert.ToDouble(GrdInv[rowcount - 1, 8]);
                                                GrdInv[rowcount - 1, 9] = dtM2.Rows[k]["PendingQty"];
                                                Pend = Pend + Convert.ToDouble(GrdInv[rowcount - 1, 9]);
                                                GrdInv[rowcount - 1, 10] = dtM2.Rows[k]["CustomerPartNo"];
                                                rowcount++;
                                            }
                                            GrdInv.AutoSizeCols();
                                            GrdInv.Rows[0].AllowMerging = true;
                                            GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


                                        }
                                    }

                                }
                                GrdInv.Subtotal(AggregateEnum.Clear);
                                for (int c = 4; c <= 9; c++)
                                {
                                    if (c != 6 && c != 7)
                                    {
                                        GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                                    }
                                }
                                GrdInv.AutoSizeCols();
                            }
                            else
                            {
                                GrdInv.Cols.Count = 10;
                                GrdInv.Rows.Count = 1;
                                DataTable dtM = new DataTable();
                                DataTable dtM1 = new DataTable();
                                DataTable dtM2 = new DataTable();
                                DataTable dtL1 = new DataTable();
                                DataTable dtL2 = new DataTable();
                                Double In = 0.00, Out = 0.00, Pend = 0.00;
                                dtM = Bl.SelectSTInOutReport(TxtLocationCode.Text, TxtJobCardNo.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "ST", CmbProcessType.Text, CmbStockType.Text, TxtSubConCode.Text);

                                if (dtM.Rows.Count > 0)
                                {
                                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                                    GrdInv.Tree.Column = 0;

                                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                                    GrdInv[0, 0] = "Outward No";
                                    GrdInv[0, 1] = "Outward Date";
                                    GrdInv[0, 2] = "Item Code";
                                    GrdInv[0, 3] = "Item Name";
                                    GrdInv[0, 4] = "Outward Qty";
                                    GrdInv[0, 5] = "Inward No";
                                    GrdInv[0, 6] = "Inward Date";
                                    GrdInv[0, 7] = "Inward Qty";
                                    GrdInv[0, 8] = "Pending Qty";
                                    GrdInv[0, 9] = "CustomerPartNo";

                                    int j = 0;
                                    for (int i = 1; i <= dtM.Rows.Count; i++)
                                    {
                                        GrdInv.Rows.Add();
                                        GrdInv[i, 0] = dtM.Rows[j]["OutwardNo"].ToString();
                                        GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["OutwardDate"]).ToString("dd/MM/yyyy");
                                        GrdInv[i, 2] = dtM.Rows[j]["ItemCode"].ToString();
                                        GrdInv[i, 3] = dtM.Rows[j]["ItemName"].ToString();
                                        GrdInv[i, 4] = dtM.Rows[j]["POQuantity"];
                                        In = In + Convert.ToDouble(GrdInv[i, 4]);
                                        GrdInv[i, 5] = dtM.Rows[j]["STInwardNo"].ToString();
                                        if (Convert.ToString(dtM.Rows[j]["STInwardNo"]) == "")
                                        {
                                            GrdInv[i, 6] = "";
                                        }
                                        else
                                        {
                                            GrdInv[i, 6] = Convert.ToDateTime(dtM.Rows[j]["STInwardDate"]).ToString("dd/MM/yyyy");
                                        }
                                        GrdInv[i, 7] = dtM.Rows[j]["RecQuantity"];
                                        Out = Out + Convert.ToDouble(GrdInv[i, 7]);
                                        GrdInv[i, 8] = dtM.Rows[j]["PendingQty"];
                                        Pend = Pend + Convert.ToDouble(GrdInv[i, 8]);
                                        GrdInv[i, 9] = dtM.Rows[j]["CustomerPartNo"];
                                        j++;
                                    }
                                    GrdInv.AutoSizeCols();
                                    GrdInv.Rows[0].AllowMerging = true;
                                    GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                                    GrdInv.Subtotal(AggregateEnum.Clear);
                                    for (int c = 3; c <= 8; c++)
                                    {
                                        if (c != 5 && c != 6)
                                        {
                                            GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                                            GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                                        }
                                    }
                                    GrdInv.AutoSizeCols();
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please Choose Stock Type");
                            return;
                        }
                    }


                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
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
           // SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            //SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
           // SW1.CheckDate(TxtFrom, TxtTo);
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
           // SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            //if (TxtTo.Text != "")
            //{
            //    if (SW1.ValidateLeafYear(TxtTo) == false)
            //    {
            //        SW1.CheckDate(TxtFrom, TxtTo);
            //    }

            //    else
            //    {
            //        MessageBox.Show("Invalidate Date");
            //        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    }
            //}
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW1.CheckDate(TxtFrom, TxtTo);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtItemCode.Clear();
            TxtJobCardNo.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtSubConCode.Clear();
            TxtSubConName.Clear();
              
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            CmbProcessType.Text = "ST&Process";
            GrdInv.Cols.Count = 10;
            GrdInv.Rows.Count = 1;
            comboBox1.SelectedIndex = -1;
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
            PrintDocument pd = GrdInv.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInv.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void FrmSTInOutReport_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            CmbProcessType.Text = "ST&Process";
            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationCode", "1");
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationName", "1");

            comboBox1.Visible = false;
            
        }

        private void FrmSTInOutReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            //e.Cancel = true;
            //SW.SWCallSave(this, "EXIT");
            //SW.SWFormButtonStatus(this, "Exit");
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }

        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("JobCard");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
            FrmV.Show(this);
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
            FrmV.Show(this);
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void CmbProcessType_SelectedIndexChanged(object sender, EventArgs e)
        {
            CmbStockType.Text = "";
            GrdInv.Rows.Count = 1;
            if (CmbProcessType.Text == "ST")
            {
                lblStockType.Visible = true;
                CmbStockType.Visible = true;
                label3.Visible = false;
                TxtJobCardNo.Visible = false;
                TxtItemCode.Clear();
            }
            else
            {
                lblStockType.Visible = false;
                CmbStockType.Visible = false;
                label3.Visible = true;
                TxtJobCardNo.Visible = true;
                TxtItemCode.Clear();
            }
        }

        private void CmbStockType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdInv.Rows.Count = 1;
            if (CmbStockType.Text == "Item Stock")
            {
                label3.Visible = false;
                TxtJobCardNo.Visible = false;
                TxtItemCode.Clear();
                TxtJobCardNo.Clear();
            
            }
            else
            {
                label3.Visible = true;
                TxtJobCardNo.Visible = true;
                TxtItemCode.Clear();
                TxtJobCardNo.Clear();
            }
        }

        private void TxtTo_Validated()
        {

        }

        private void Summary_CheckedChanged(object sender, EventArgs e)
        {
               string Srevflag = "";
                if (Summary.Checked == true)
                {
                    Srevflag = "1";
                }
                else
                {
                    Srevflag = "0";
                }


                if (Srevflag == "1")
                {
                    comboBox1.Visible = true;
                    CmbProcessType.Visible = false;
                    CmbStockType.Visible = false;
                    lblStockType.Visible = false;
                    label4.Visible = false;
                
                }

                else
                {
                    comboBox1.Visible = false;
                    label4.Visible = true;
                    CmbProcessType.Visible = true;
                }
        }

        private void TxtBranchCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Please select the Location", SW.strCompanyName);
                return;
            }

        }

        private void TxtSubConCode_Enter(object sender, EventArgs e)
        {
            lblLocHelp1.Visible = false;
        }

        private void TxtSubConCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSubConCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInOutReport");
                FrmV.Show(this);
                e.Handled = true;
            }

        }

        private void TxtSubConCode_Leave(object sender, EventArgs e)
        {
            lblLocHelp1.Visible = true;
        }

          



    }
}
