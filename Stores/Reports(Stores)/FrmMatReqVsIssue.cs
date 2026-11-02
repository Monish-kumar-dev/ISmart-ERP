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
    public partial class FrmMatReqVsIssue : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        
        DataTable dt = new DataTable();
       
        
         public FrmMatReqVsIssue()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                CmbType.Text = "Pending Details";
                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                FlexMatReqVsIssue.Cols = 16;
               FlexMatReqVsIssue.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //dt = BL.SelectMatReqVsIssue(TxtMatReqno.Text, TxtMatIssNo.Text, TxtProdCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess",CmbType.Text);

                DataSet DS = new DataSet();
                DS = BL.SelectMatReqVsIssueDS(TxtMatReqno.Text, TxtMatIssNo.Text, TxtProdCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "BtnProcess", CmbType.Text, TxtJobCardNo.Text, txtItemCodeWip.Text,TxtLocationCode.Text);
                if (DS.Tables[0].Rows.Count > 0)
                {

                    FlexMatReqVsIssue.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexMatReqVsIssue.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);


                    FlexMatReqVsIssue.Tree.Column = 0;
                    FlexMatReqVsIssue.Tree.Style = TreeStyleFlags.CompleteLeaf;

                    if (CmbType.Text == "Summary Details")
                    {
                        FlexMatReqVsIssue[0, 0] = "Request No";
                        FlexMatReqVsIssue[0, 1] = "Request Date";
                        FlexMatReqVsIssue.set_ColHidden(2, false);
                        FlexMatReqVsIssue[0, 2] = "Material Issue No";
                        FlexMatReqVsIssue[0, 3] = "Jobcard No";
                        FlexMatReqVsIssue[0, 4] = "Part Code";
                        FlexMatReqVsIssue[0, 5] = "Customer Part No";
                        FlexMatReqVsIssue[0, 6] = "Part Name";
                        FlexMatReqVsIssue[0, 7] = "Jobcard Qty";
                        FlexMatReqVsIssue[0, 8] = "UOM";
                        FlexMatReqVsIssue[0, 9] = "Item Code";
                        FlexMatReqVsIssue[0, 10] = "Item Name";
                        FlexMatReqVsIssue[0, 11] = "Customer Part No";
                        FlexMatReqVsIssue[0, 12] = "Required Qty";
                        FlexMatReqVsIssue[0, 13] = "Issue Qty";
                        FlexMatReqVsIssue[0, 14] = "Return Qty";
                        FlexMatReqVsIssue[0, 15] = "Pending Qty";
                        //FlexMatReqVsIssue.set_ColHidden(14, true);

                        //*** Level One ***//
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;

                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 2] = DS.Tables[0].Rows[i]["IssueNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] = DS.Tables[0].Rows[i]["ItemCode"].ToString();                           
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo","Tbl_ItemHd","ItemCode",DS.Tables[0].Rows[i]["ItemCode"].ToString());
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = DS.Tables[0].Rows[i]["Qty"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = DS.Tables[0].Rows[i]["UOM"].ToString();

                            if (DS.Tables[1].Rows.Count > 0)
                            {


                                var Results = from row in DS.Tables[1].AsEnumerable()
                                              where ((row.Field<string>("RequestNo") == DS.Tables[0].Rows[i]["RequestNo"].ToString() && row.Field<string>("IssueNo") == DS.Tables[0].Rows[i]["IssueNo"].ToString() && row.Field<string>("JobCardNo") == DS.Tables[0].Rows[i]["JobCardNo"].ToString() && row.Field<string>("ItemCode") == DS.Tables[0].Rows[i]["ItemCode"].ToString()))
                                              select row;
                                DataTable Found = new DataTable();
                                if (Results.Any())
                                {
                                    Found = Results.CopyToDataTable();
                                }
                                if (Found.Rows.Count > 0)
                                {
                                    for (int j = 0; j < Found.Rows.Count; j++)
                                    {
                                        //if (DS.Tables[0].Rows[i]["RequestNo"].ToString() == DS.Tables[1].Rows[j]["RequestNo"].ToString())
                                        //{
                                        //    if (DS.Tables[0].Rows[i]["IssueNo"].ToString() == DS.Tables[1].Rows[j]["IssueNo"].ToString())
                                        //    {
                                        //        if (DS.Tables[0].Rows[i]["JobCardNo"].ToString() == DS.Tables[1].Rows[j]["JobCardNo"].ToString())
                                        //        {
                                        //            if (DS.Tables[0].Rows[i]["ItemCode"].ToString() == DS.Tables[1].Rows[j]["ItemCode"].ToString())
                                        //            {
                                                        FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;
                                                        FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, false);
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = Found.Rows[j]["MaterialCode"].ToString();
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 10] = Found.Rows[j]["MaterialName"].ToString();
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 11] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Found.Rows[j]["MaterialCode"].ToString());
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 12] = Convert.ToDouble(Found.Rows[j]["ReqQty"]).ToString("F2");
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 13] = Convert.ToDouble(Found.Rows[j]["IssQty"]).ToString("F2");
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 14] = Convert.ToDouble(Found.Rows[j]["RetQty"]).ToString("F2");
                                                        // FlexMatReqVsIssue[i, 13] = dt.Rows[i - 1]["ExpQty"].ToString();
                                                        //Double Pending = 0;
                                                        //if (!string.IsNullOrEmpty(DS.Tables[1].Rows[j]["ReqQty"].ToString()) && !string.IsNullOrEmpty(DS.Tables[1].Rows[j]["IssueQty"].ToString()))
                                                        //{
                                                        //    if(Convert.ToDouble(DS.Tables[1].Rows[j]["ReqQty"]) >= Convert.ToDouble(DS.Tables[1].Rows[j]["IssueQty"]))
                                                        //    {
                                                        //        Pending = (Convert.ToDouble(DS.Tables[1].Rows[j]["ReqQty"]) - Convert.ToDouble(DS.Tables[1].Rows[j]["IssueQty"]));
                                                        //    }
                                                        //    else
                                                        //    {
                                                        //        Pending = 0;
                                                        //    }
                                                        //}
                                                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 15] = Convert.ToDouble(Found.Rows[j]["PndQty"]).ToString("F2");
                                                        FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, true);
                                                        FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.DarkBlue);

                                        //            }
                                        //        }
                                        //    }
                                        //}
                                    }
                                }
                            }
                        }

                    }
                    else if (CmbType.Text == "Pending Details")
                    {
                        FlexMatReqVsIssue[0, 0] = "Request No";
                        FlexMatReqVsIssue[0, 1] = "Request Date";
                        FlexMatReqVsIssue.set_ColHidden(2, true);
                        FlexMatReqVsIssue[0, 3] = "Jobcard No";
                        FlexMatReqVsIssue[0, 4] = "Part Code";
                        FlexMatReqVsIssue[0, 5] = "Customer Part No";
                        FlexMatReqVsIssue[0, 6] = "Part Name";
                        FlexMatReqVsIssue[0, 7] = "Jobcard Qty";
                        FlexMatReqVsIssue[0, 8] = "UOM";
                        FlexMatReqVsIssue[0, 9] = "Item Code";
                        FlexMatReqVsIssue[0, 10] = "Item Name";
                        FlexMatReqVsIssue[0, 11] = "Customer Part No";
                        FlexMatReqVsIssue[0, 12] = "Required Qty";
                        FlexMatReqVsIssue[0, 13] = "Issue Qty";
                        FlexMatReqVsIssue[0, 14] = "Return Qty";
                        FlexMatReqVsIssue[0, 15] = "Pending Qty";
                        //FlexMatReqVsIssue.set_ColHidden(14, true);

                        //*** Level One ***//
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;

                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = DS.Tables[0].Rows[i]["ReqNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] = Convert.ToDateTime(DS.Tables[0].Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo","tbl_ItemHd","ItemCode",DS.Tables[0].Rows[i]["ItemCode"].ToString());
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = DS.Tables[0].Rows[i]["Qty"].ToString();
                            FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = DS.Tables[0].Rows[i]["UOM"].ToString();

                            if (DS.Tables[1].Rows.Count > 0)
                            {
                                for (int j = 0; j < DS.Tables[1].Rows.Count; j++)
                                {
                                    if (DS.Tables[0].Rows[i]["ReqNo"].ToString() == DS.Tables[1].Rows[j]["ReqNo"].ToString())
                                    {
                                        if (DS.Tables[0].Rows[i]["JobCardNo"].ToString() == DS.Tables[1].Rows[j]["JobCardNo"].ToString())
                                        {
                                            if (DS.Tables[0].Rows[i]["ItemCode"].ToString() == DS.Tables[1].Rows[j]["ItemCode"].ToString())
                                            {
                                                FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;
                                                FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, false);
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = DS.Tables[1].Rows[j]["MaterialCode"].ToString();
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 10] = DS.Tables[1].Rows[j]["MaterialName"].ToString();
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 11] = SW.SWGet_Name("CustomerPartNo", "tbl_ItemHd", "ItemCode", DS.Tables[1].Rows[j]["MaterialCode"].ToString());
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 12] = Convert.ToDouble(DS.Tables[1].Rows[j]["ReqQty"]).ToString("F2");
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 13] = Convert.ToDouble(DS.Tables[1].Rows[j]["IssQty"]).ToString("F2");
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 14] = Convert.ToDouble(DS.Tables[1].Rows[j]["RetQty"]).ToString("F2");
                                                // FlexMatReqVsIssue[i, 13] = dt.Rows[i - 1]["ExpQty"].ToString();
                                                //Double Pending = 0;
                                                //if (!string.IsNullOrEmpty(DS.Tables[1].Rows[j]["ReqQty"].ToString()) && !string.IsNullOrEmpty(DS.Tables[1].Rows[j]["IssueQty"].ToString()))
                                                //{
                                                //    if(Convert.ToDouble(DS.Tables[1].Rows[j]["ReqQty"]) >= Convert.ToDouble(DS.Tables[1].Rows[j]["IssueQty"]))
                                                //    {
                                                //        Pending = (Convert.ToDouble(DS.Tables[1].Rows[j]["ReqQty"]) - Convert.ToDouble(DS.Tables[1].Rows[j]["IssueQty"]));
                                                //    }
                                                //    else
                                                //    {
                                                //        Pending = 0;
                                                //    }
                                                //}
                                                FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 15] = Convert.ToDouble(DS.Tables[1].Rows[j]["PndQty"]).ToString("F2");
                                                FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, true);
                                                FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.DarkBlue);

                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                   
                   
                    //FlexMatReqVsIssue.Rows[0].AllowMerging = true;
                    //FlexMatReqVsIssue.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    //FlexMatReqVsIssue.Tree.Sort(6, SortFlags.None, 0, 5);
                    //FlexMatReqVsIssue.Subtotal(AggregateEnum.Clear);
                    ////for (int c = 6; c < FlexMatReqVsIssue.Cols.Count; c++)
                    //{
                    //    //FlexMatReqVsIssue.Subtotal(AggregateEnum.Sum, 0, 5, 6);
                    //    FlexMatReqVsIssue.Subtotal(AggregateEnum.Sum, 0, 5, 10);
                    //    FlexMatReqVsIssue.Subtotal(AggregateEnum.Sum, 0, 5,11);
                    //    //FlexMatReqVsIssue.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                    //    FlexMatReqVsIssue.Subtotal(AggregateEnum.Sum, 0, 5, 12);
                    //    FlexMatReqVsIssue.SubtotalPosition = SubtotalPositionEnum.AboveData;
                    //}


                    //FlexMatReqVsIssue.Refresh();
                }





            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadCummulativeReport()
        {

            FlexMatReqVsIssue.Cols = 9;
            FlexMatReqVsIssue.Rows = 1;
             if (CmbType.Text == "Pending Cumulative Report")
               {

                   FlexMatReqVsIssue[0, 0] = "Item Code";
                   FlexMatReqVsIssue[0, 1] = "Customer Part No";
                   FlexMatReqVsIssue[0, 2] = "Item Name";
                   FlexMatReqVsIssue[0, 3] = "Pending Quanlity";
                   FlexMatReqVsIssue[0, 4] = "Main Store  Qty";
                   FlexMatReqVsIssue[0, 5] = "QC Pending  Qty";
                   FlexMatReqVsIssue[0, 6] = "Inward Qty";
                   FlexMatReqVsIssue[0, 7] = "WIP";
                   FlexMatReqVsIssue[0, 8] = "LinePending";
                   FlexMatReqVsIssue.set_ColWidth(0, 150);
                   FlexMatReqVsIssue.set_ColWidth(1, 200);
                   FlexMatReqVsIssue.set_ColWidth(2, 250);
                   FlexMatReqVsIssue.set_ColWidth(3, 100);
                   FlexMatReqVsIssue.set_ColWidth(4, 100);
                   FlexMatReqVsIssue.set_ColWidth(5, 100);
                   FlexMatReqVsIssue.set_ColWidth(6, 100);
                   FlexMatReqVsIssue.set_ColWidth(7, 100);
                   FlexMatReqVsIssue.set_ColWidth(8, 100);

                 //  FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexMatReqVsIssue.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftCenter);

                  DataSet DS1 = new DataSet();
                  DS1 = BL.SelectMatReqVsIssueDS(TxtLocationCode.Text, "", TxtItemCode.Text, "", "", "", "BtnProcess1", CmbType.Text, "",txtItemCodeWip.Text,TxtLocationCode.Text);
                if (DS1.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i < DS1.Tables[0].Rows.Count; i++)
                    {
                        FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;

                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = DS1.Tables[0].Rows[i]["ItemCode"].ToString();
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] = SW.SWGet_Name("CustomerPartNo","Tbl_ItemHd","ItemCode",DS1.Tables[0].Rows[i]["ItemCode"].ToString());
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 2] = DS1.Tables[0].Rows[i]["ItemName"].ToString();
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = Convert.ToDouble(DS1.Tables[0].Rows[i]["PndQty"]).ToString("F2");
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] =  Convert.ToDouble(DS1.Tables[0].Rows[i]["MainStore"]).ToString("F2");
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] =  Convert.ToDouble(DS1.Tables[0].Rows[i]["QCPending"]).ToString("F2");
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = Convert.ToDouble( DS1.Tables[0].Rows[i]["Inward"]).ToString("F2");
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] =  Convert.ToDouble(DS1.Tables[0].Rows[i]["WIP"]).ToString("F2");
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = Convert.ToDouble(DS1.Tables[0].Rows[i]["LinePending"]).ToString("F2");


                    }
              }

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

                case "Location":
                    if (CmbType.Text == "Item Vs WIP")
                    {
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,Tbl_MatReqHd b,UserLocation c where a.LocationCode=b.LocationCode and a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location where 1=1", "Location", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                        break;

                case "Item1":
                    SW.SWComSearch("select distinct b.ItemCode,a.ItemName from Tbl_ItemHd a, Tbl_MatReqDt b where b.ItemCode=a.ItemCode", "Item1", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ItemCumulative":
                    SW.SWComSearch(" Select distinct  a.MaterialCode ,b.ItemName,b.CustomerPartNo from ViwReqVsIssues a,Tbl_ItemHd b,Tbl_MatReqHd c,Tbl_MatReqDt d where a.MaterialCode=b.ItemCode and d.ItemCode=a.MaterialCode and b.ItemCode=d.ItemCode and c.ReqNo=d.ReqNo  and a.PndQty>0 ", "ItemCumulative", "a.MaterialCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemWipPending":
                    string string4 = "select distinct a.MaterialCode,b.ItemName,b.CustomerPartNo from ViwReqVsIssues a,ViwItemAllDetails b,Tbl_MatReqHd c,Tbl_MatReqinn d where a.ReqNo=d.ReqNo and a.MaterialCode=b.ItemCode and a.ReqNo=c.ReqNo and c.LocationCode='" + TxtLocationCode.Text + "'  and c.AccYear='" + MdlAuto.StrAccYear + "' and c.ReqDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                     if (TxtMatReqno.Text != "")
                        {
                            string4 = string4 + "and" + " " + "c.ReqNo=" + "'" + TxtMatReqno.Text + "'";
                        }

                    if (TxtProdCode.Text != "")
                        {
                            string4 = string4 + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }
                   if (TxtJobCardNo.Text != "")
                    {
                        string4 = string4 + "and" + " " + "d.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                    }
                   SW.SWComSearch(string4, "ItemWip", "a.MaterialCode", "b.ItemName", this, "where", "Item Code", "Item Name","", "b.CustomerPartNo ", "Customer PartNo ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ItemWip":
                    string str4 = "select distinct b.ItemCode,d.ItemName,d.CustomerPartNo from Tbl_MatReqinn a,Tbl_ItemIssueStock b,Tbl_MatReqHd c,Tbl_ItemHd d where a.ReqNo=c.ReqNo and a.JobCardNo=b.JobCardNo and a.InnerItemCode=b.ItemCode and b.IssueQty>0 and b.ItemCode=d.ItemCode and c.LocationCode='" + TxtLocationCode.Text + "'  and c.AccYear='" + MdlAuto.StrAccYear + "' and c.ReqDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                     if (TxtMatReqno.Text != "")
                        {
                            str4 = str4 + "and" + " " + "c.ReqNo=" + "'" + TxtMatReqno.Text + "'";
                        }

                    if (TxtProdCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }
                   if (TxtJobCardNo.Text != "")
                    {
                        str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                    }
                   SW.SWComSearch(str4, "ItemWip", " b.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name","", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
        
                   
                    break;
                case "JobCardWip":

                    string str = "select distinct a.JobCardNo,b.ItemCode from Tbl_MatReqinn a,Tbl_ItemIssueStock b,Tbl_MatReqHd c where a.ReqNo=c.ReqNo and a.JobCardNo=b.JobCardNo and a.InnerItemCode=b.ItemCode and b.IssueQty>0 and c.LocationCode='" + TxtLocationCode.Text + "'  and c.AccYear='" + MdlAuto.StrAccYear + "' and c.ReqDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtMatReqno.Text != "")
                        {
                            str = str + "and" + " " + "c.ReqNo=" + "'" + TxtMatReqno.Text + "'";
                        }

                    if (TxtProdCode.Text != "")
                        {
                            str = str + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }
                    if (txtItemCodeWip.Text != "")
                    {
                        str = str + "and" + " " + "b.ItemCode=" + "'" + txtItemCodeWip.Text + "'";
                    }
                    SW.SWComSearch(str, "JobCardWip", " a.JobCardNo", "b.ItemCode", this, "where", "JobCard No", "Item Code", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    break;
                case "MatReqWip":

                    string str1 = "select distinct a.ReqNo,c.ReqDt from Tbl_MatReqinn a,Tbl_ItemIssueStock b,Tbl_MatReqHd c where a.ReqNo=c.ReqNo and a.JobCardNo=b.JobCardNo and a.InnerItemCode=b.ItemCode and b.IssueQty>0 and c.LocationCode='" + TxtLocationCode.Text + "'  and c.AccYear='" + MdlAuto.StrAccYear + "' and c.ReqDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtJobCardNo.Text != "")
                    {
                        str1 = str1 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                    }

                    if (TxtProdCode.Text != "")
                    {
                        str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                    }

                    if (txtItemCodeWip.Text != "")
                    {
                        str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + txtItemCodeWip.Text + "'";
                    }
                    SW.SWComSearch(str1, "MatReqWip", " a.ReqNo", "c.ReqDt", this, "where", "Request No", "Request Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    break;
                case "ProductWip":

                    string str2 = "select distinct  a.ItemCode,d.ItemName,d.CustomerPartNo from Tbl_MatReqinn a,Tbl_ItemIssueStock b,Tbl_MatReqHd c,Tbl_ItemHd d where a.ReqNo=c.ReqNo and a.JobCardNo=b.JobCardNo and a.InnerItemCode=b.ItemCode and b.IssueQty>0 and a.ItemCode=d.ItemCode and c.LocationCode='" +TxtLocationCode.Text + "'  and c.AccYear='" + MdlAuto.StrAccYear + "' and c.ReqDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                    if (TxtJobCardNo.Text != "")
                    {
                        str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                    }

                    if (TxtMatReqno.Text != "")
                    {
                        str2 = str2 + "and" + " " + "c.ReqNo=" + "'" + TxtMatReqno.Text + "'";
                    }
                    if (txtItemCodeWip.Text != "")
                    {
                        str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + txtItemCodeWip.Text + "'";
                    }
                    SW.SWComSearch(str2, "ProductWip", " a.ItemCode", "d.ItemName", this, "where", "Item Code", "Item Name", "Asc", "d.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");


                    break;
              

                case "MatIssue":

                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        /////ALL////
                        if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and A.RequestNo = '" + TxtMatReqno.Text + "' and B.ItemCode ='" + TxtProdCode.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        ///Any One////
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and B.ItemCode ='" + TxtProdCode.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and A.RequestNo = '" + TxtMatReqno.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and B.JobCardNo = '" + TxtJobCardNo.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        //Any Two///
                        else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and B.ItemCode ='" + TxtProdCode.Text + "' and A.RequestNo = '" + TxtMatReqno.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and A.RequestNo = '" + TxtMatReqno.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.IssueNo,IssueDate,B.JobCardNo,B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_ItemHd C where A.IssueNo = B.IssueNo and B.ItemCode = C.ItemCode and B.ItemCode ='" + TxtProdCode.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "' and IssueDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatIssue", "A.IssueNo", "IssueDate", this, "where", "Issue No", "Issue Date", "Asc", "B.JobCardNo", "JobCard No", "B.ItemCode", "Product Code", "C.ItemName", "Product Name", "C.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    break;

                case "MatRequest":
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                    if (CmbType.Text == "Summary Details")
                    {
                        //ALL//
                        if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and A.IssueNo = '" + TxtMatIssNo.Text + "' and B.JobCardNo ='"+ TxtJobCardNo.Text +"' and B.ItemCode ='" + TxtProdCode.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                            //Any One//
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and A.IssueNo = '" + TxtMatIssNo.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.JobCardNo ='" + TxtJobCardNo.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode ='" + TxtProdCode.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //Any Two //
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and A.IssueNo = '" + TxtMatIssNo.Text + "' and B.ItemCode ='" + TxtProdCode.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.JobCardNo ='" + TxtJobCardNo.Text + "' and B.ItemCode ='" + TxtProdCode.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT C.ReqNo,C.ReqDt FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and A.IssueNo = '" + TxtMatIssNo.Text + "' and B.JobCardNo ='" + TxtJobCardNo.Text + "'", "MatRequest", "C.ReqNo", "C.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                    }
                    else
                    {
                        /////ALL////
                        if ((string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.ReqNo,B.ReqDt,A.JobCardno,A.ItemCode,C.ItemName FROM ViwReqVsIssues A,Tbl_MatReqHd B,Tbl_ItemHd C where A.ReqNo = B.ReqNo and A.ItemCode = C.ItemCode and B.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.PndQty>0", "MatRequest", "A.ReqNo", "B.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "A.JobCardno", "JobCard No", "A.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        //Any Two///
                        else if ((!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.ReqNo,B.ReqDt,A.JobCardno,A.ItemCode,C.ItemName FROM ViwReqVsIssues A,Tbl_MatReqHd B,Tbl_ItemHd C where A.ReqNo = B.ReqNo and A.ItemCode = C.ItemCode and A.ItemCode = '" + TxtProdCode.Text + "' and B.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.PndQty>0", "MatRequest", "A.ReqNo", "B.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "A.JobCardno", "JobCard No", "A.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.ReqNo,B.ReqDt,A.JobCardno,A.ItemCode,C.ItemName FROM ViwReqVsIssues A,Tbl_MatReqHd B,Tbl_ItemHd C where A.ReqNo = B.ReqNo and A.ItemCode = C.ItemCode and A.JobCardno = '" + TxtJobCardNo.Text + "' and B.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.PndQty>0", "MatRequest", "A.ReqNo", "B.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "A.JobCardno", "JobCard No", "A.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.ReqNo,B.ReqDt,A.JobCardno,A.ItemCode,C.ItemName FROM ViwReqVsIssues A,Tbl_MatReqHd B,Tbl_ItemHd C where A.ReqNo = B.ReqNo and A.ItemCode = C.ItemCode and A.JobCardno = '" + TxtJobCardNo.Text + "' and A.ItemCode = '" + TxtProdCode.Text + "' and B.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.PndQty>0", "MatRequest", "A.ReqNo", "B.ReqDt", this, "where", "Material Request No", "Material Request Date", "Asc", "A.JobCardno", "JobCard No", "A.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        }
                    }
                    }
                     else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    
                    break;

                case "JobCard":
                        if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                    if (CmbType.Text == "Summary Details")
                    {
                        if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and A.ReqNo = '" + TxtMatReqno.Text + "'  and A.ItemCode = '" + TxtProdCode.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                            //Any One//
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ItemCode = '" + TxtProdCode.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        //Any Two //
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and A.ItemCode = '" + TxtProdCode.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "'  and A.ItemCode = '" + TxtProdCode.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)) && (!string.IsNullOrEmpty(TxtMatReqno.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and A.ReqNo = '" + TxtMatReqno.Text + "'", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        /////ALL////
                        if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "'  and A.ItemCode = '" + TxtProdCode.Text + "' and A.PndQty>0", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.PndQty>0", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        ///Any One////
                        else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtProdCode.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ItemCode = '" + TxtProdCode.Text + "' and A.PndQty>0", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtProdCode.Text)))
                        {
                            SW.SWComSearch("SELECT DISTINCT A.JobCardNo,A.ItemCode,B.ItemName FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "' and A.PndQty>0", "JobCard", "A.JobCardNo", "A.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                        }
                     else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    break;

                case "Item":
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (CmbType.Text == "Summary Details")
                        {
                            //ALL//
                            if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and C.ReqNo = '" + TxtMatReqno.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                                //Any One ///
                            else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and C.ReqNo = '" + TxtMatReqno.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and B.JobCardNo = '" + TxtJobCardNo.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                                //Any Two//

                            else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and C.ReqNo = '" + TxtMatReqno.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and C.ReqNo = '" + TxtMatReqno.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "D.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtMatIssNo.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT B.ItemCode,D.ItemName,D.CustomerPartNo FROM Tbl_MatIssHd A,Tbl_MatIssDt B,Tbl_MatReqHd C,Tbl_ItemHd D where A.IssueNo = B.IssueNo and A.RequestNo = C.ReqNo and B.ItemCode = D.ItemCode and A.IssueNo = '" + TxtMatIssNo.Text + "' and B.JobCardNo = '" + TxtJobCardNo.Text + "'", "Item", "B.ItemCode", "D.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            /////ALL////
                            if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "' and A.JobCardno = '" + TxtJobCardNo.Text + "'  and A.PndQty > 0", "Item", "A.ItemCode", "B.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.PndQty > 0", "Item", "A.ItemCode", "B.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            ///Any One////
                            else if ((string.IsNullOrEmpty(TxtMatReqno.Text)) && (!string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.JobCardno = '" + TxtJobCardNo.Text + "'  and A.PndQty > 0", "Item", "A.ItemCode", "B.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if ((!string.IsNullOrEmpty(TxtMatReqno.Text)) && (string.IsNullOrEmpty(TxtJobCardNo.Text)))
                            {
                                SW.SWComSearch("SELECT DISTINCT A.ItemCode,B.ItemName,B.CustomerPartNo FROM ViwReqVsIssues A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.ReqNo = '" + TxtMatReqno.Text + "' and A.PndQty > 0", "Item", "A.ItemCode", "B.ItemName", this, "where", "Product Code", "Product Name ", "Desc", "B.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    break;                                   
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "MatIssue":
                    TxtMatIssNo.Text = FrmView.listvar;
                    TxtProdCode.Focus();
                    break;
                case "MatRequest":
                    TxtMatReqno.Text = FrmView.listvar;
                    TxtMatIssNo.Focus();
                    break;
                case "Item":
                    TxtProdCode.Text = FrmView.listvar;
                    TxtProdName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "JobCard":
                    TxtJobCardNo.Text = FrmView.listvar;
                    BtnProcess.Focus();
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "Item1":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;
                case "ItemCumulative":
                     TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;
                case "ItemWip":
                    txtItemCodeWip.Text=FrmView.listvar;
                    txtItemNameWip.Text = FrmView.ListSubVar;
                    break;
                case "JobCardWip":
                    TxtJobCardNo.Text = FrmView.listvar;
                    break;
                case "MatReqWip":
                    TxtMatReqno.Text = FrmView.listvar;
                    break;
                case "ProductWip":
                    TxtProdCode.Text = FrmView.listvar;
                    TxtProdName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (CmbType.Text == "Pending Cumulative Report")
                {
                    LoadCummulativeReport();
                }
                else if (CmbType.Text == "Item Vs WIP")
                {
                    LoadWIP();
                }
                else
                {
                    LoadReport(TxtProdCode.Text);
                }
            }
            else
            {
                MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            CmbType.Text = "Pending Details";
            dt.Rows.Clear();
            FlexMatReqVsIssue.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            CmbType.Text = "Pending Details";
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexMatReqVsIssue.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexMatReqVsIssue.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexMatReqVsIssue.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtMatReqno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {
                        
                            Callsearch("MatReqWip");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                      
                    }
                    else
                    {
                        Callsearch("MatRequest");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtMatReqno, LblHp4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {

                        Callsearch("MatReqWip");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                    else
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MatRequest");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                        }


                        else
                        {
                            e.SuppressKeyPress = false;
                            TxtMatReqno.Clear();
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (CmbType.Text == "Item Vs WIP")
                        {
                            
                                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                                {
                                    Callsearch("MatRequest");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                    FrmV.Show(this);
                                }
                                e.Handled = true;
                         
                        }
                        else
                        {
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("MatRequest");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                FrmV.Show(this);
                            }
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtMatReqno.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatReqno_Leave(object sender, EventArgs e)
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

        private void TxtProdName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {                        
                            Callsearch("ProductWip");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                    }
                   

                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                    
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtProdName, LblHp4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {
                        
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("ProductWip");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                FrmV.Show(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                        
                    }

                   
                    else
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtProdCategoryCode.Clear();
                        TxtProdCode.Clear();
                        TxtProdName.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (CmbType.Text == "Item Vs WIP")
                        {
                             Callsearch("ProductWip");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                FrmV.Show(this);
                                e.Handled = true;
                        
                        }

                      
                        else
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdName_Leave(object sender, EventArgs e)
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

        private void TxtMatIssNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("MatIssue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatIssNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtMatIssNo, LblHp4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatIssNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MatIssue");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtMatIssNo.Clear();
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatIssNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        Callsearch("MatIssue");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtMatIssNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatIssNo_Leave(object sender, EventArgs e)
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

        private void CmbType_SelectedValueChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Pending Details")
            {
                TxtMatIssNo.Visible = false;
                LblMatIss.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                lblItem.Visible = false;
                LblMainGroup.Visible = true;
                LblProdName.Visible = true;
                TxtMatReqno.Visible = true;
                TxtJobCardNo.Visible = true;
                TxtProdName.Visible = true;
                TxtProdCode.Visible = true;
                TxtProdCategoryCode.Visible = true;
                LblFrom.Visible = true;
                LblTo.Visible = true;
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                label1.Visible = true;
                txtItemCodeWip.Visible = true;
                txtItemNameWip.Visible = true;
                lblitemwip.Visible = true;

                SW.SWCntrlsClear(this);
                FlexMatReqVsIssue.Rows = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            else if (CmbType.Text == "Summary Details")
            {
                TxtMatIssNo.Visible = true;
                LblMatIss.Visible = true;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                lblItem.Visible = false;
                LblMainGroup.Visible = true;
                LblProdName.Visible = true;
                TxtMatReqno.Visible = true;
                TxtJobCardNo.Visible = true;
                TxtProdName.Visible = true;
                TxtProdCode.Visible = true;
                TxtProdCategoryCode.Visible = true;
                LblFrom.Visible = true;
                LblTo.Visible = true;
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                label1.Visible = true;
                SW.SWCntrlsClear(this);
                txtItemCodeWip.Visible = false;
                txtItemNameWip.Visible = false;
                lblitemwip.Visible = false;
                FlexMatReqVsIssue.Rows = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            else if (CmbType.Text == "Item Vs WIP")
            {
                TxtMatIssNo.Visible = false;
                LblMatIss.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                lblItem.Visible = false;
                LblMainGroup.Visible = true;
                LblProdName.Visible = true;
                TxtMatReqno.Visible = true;
                TxtJobCardNo.Visible = true;
                TxtProdName.Visible = true;
                TxtProdCode.Visible = true;
                TxtProdCategoryCode.Visible = true;
                txtItemCodeWip.Visible = true;
                txtItemNameWip.Visible = true;
                lblitemwip.Visible = true;
                
                LblFrom.Visible = true;
                LblTo.Visible = true;
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
                DTP1.Visible = true;
                DTP2.Visible = true;
                label1.Visible = true;
                SW.SWCntrlsClear(this);
                FlexMatReqVsIssue.Rows = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            else
            {
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                lblItem.Visible = true;
                LblMainGroup.Visible = false;
                LblProdName.Visible = false;
                TxtMatIssNo.Visible = false;
                LblMatIss.Visible = false;
                TxtMatReqno.Visible = false;
                    TxtJobCardNo.Visible = false;
                    TxtProdName.Visible = false;
                        TxtProdCode.Visible = false;
                        TxtProdCategoryCode.Visible = false;
                        LblFrom.Visible = false;
                        LblTo.Visible = false;
                        TxtFrom.Visible = false;
                        TxtTo.Visible = false;
                        DTP1.Visible = false;
                        DTP2.Visible = false;
                        label1.Visible = false;
                        txtItemCodeWip.Visible = false;
                        txtItemNameWip.Visible = false;
                        lblitemwip.Visible = false;
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {
                        
                            Callsearch("JobCardWip");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                       
                    }
                    else
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtMatIssNo, LblHp4, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Item Vs WIP")
                    {
                       
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("JobCardWip");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                FrmV.Show(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }

                            e.Handled = true;
                      
                      
                    }
                    else
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        TxtJobCardNo.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {

                        if (CmbType.Text == "Item Vs WIP")
                        {
                            
                                Callsearch("JobCardWip");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                                FrmV.Show(this);
                                e.Handled = true;
                           
                        }
                        else
                        {
                            Callsearch("JobCard");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtJobCardNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                    FrmV.Show(this);
                    e.Handled = true;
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

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        Callsearch("ItemCumulative");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                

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

                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCumulative");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtJobCardNo.Clear();
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    Callsearch("ItemCumulative");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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
                SW.VisibleF1Hlp(TxtItemName, LblHp4, 0);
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
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemNameWip_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if (CmbType.Text == "Pending Details")
                    {
                        Callsearch("ItemWipPending");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("ItemWip");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemNameWip_Enter(object sender, EventArgs e)
        {
            LblWIP.Visible = true;
        }

        private void txtItemNameWip_Leave(object sender, EventArgs e)
        {
            LblWIP.Visible = false;
        }

        private void txtItemNameWip_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                    {
                        if (CmbType.Text == "Pending Details")
                        {
                            Callsearch("ItemWipPending");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            Callsearch("ItemWip");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                TxtMatIssNo.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemNameWip_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (!string.IsNullOrEmpty(TxtLocationCode.Text))
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbType.Text == "Pending Details")
                        {
                            Callsearch("ItemWipPending");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            Callsearch("ItemWip");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReqVsIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtMatIssNo.Clear();
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LoadWIP()
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                DataTable dtLoad = new DataTable();
                dt = BL.SelectItemVsWIPRpt(MdlAuto.StrAccYear,TxtJobCardNo.Text,txtItemCodeWip.Text,TxtLocationCode.Text,TxtProdCode.Text,TxtMatReqno.Text,TxtFrom.Text,TxtTo.Text, "BtnProcess");
                dtL1 = BL.SelectItemVsWIPRpt(MdlAuto.StrAccYear, TxtJobCardNo.Text, txtItemCodeWip.Text, TxtLocationCode.Text, TxtProdCode.Text,TxtMatReqno.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess1");
                
                FlexMatReqVsIssue.Cols = 13;
                FlexMatReqVsIssue.Rows = 1;
                if (dt.Rows.Count > 0)
                {
                    FlexMatReqVsIssue.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexMatReqVsIssue.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexMatReqVsIssue.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    FlexMatReqVsIssue.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    FlexMatReqVsIssue.AllowMerging = AllowMergingEnum.RestrictCols;
                    FlexMatReqVsIssue.AllowDragging = AllowDraggingEnum.Columns;
                    FlexMatReqVsIssue.AllowFreezing = AllowFreezingEnum.Both;
                    FlexMatReqVsIssue.AutoSizeCols();
                    FlexMatReqVsIssue[0, 0] = "Item Code";
                    FlexMatReqVsIssue[0, 1] = "Item Name";
                    FlexMatReqVsIssue[0, 2] = "JobCard No";
                    FlexMatReqVsIssue[0, 3] = "Request No";
                    FlexMatReqVsIssue[0, 4] = "Product Code";
                    FlexMatReqVsIssue[0, 5] = "Customer Part No";
                    FlexMatReqVsIssue[0, 6] = "Product Name";
                    FlexMatReqVsIssue[0, 7] = "Issue No";
                    FlexMatReqVsIssue[0, 8] = "Issue Qty";
                    FlexMatReqVsIssue[0, 9] = "WIP Qty";
                    FlexMatReqVsIssue[0, 10] = "Bal Qty";
                    FlexMatReqVsIssue[0, 11] = "WIP Weight";
                    FlexMatReqVsIssue[0, 12] = "Bal Weight";



                    System.Globalization.CultureInfo language = new System.Globalization.CultureInfo("hi-IN");
                    InputLanguage.CurrentInputLanguage = InputLanguage.FromCulture(language);
                    // Set the Format of the respective Column to Currency
                    FlexMatReqVsIssue.AllowDragging = AllowDraggingEnum.Columns;

                    FlexMatReqVsIssue.OutlineCol = 0;
                    FlexMatReqVsIssue.set_ColWidth(0, 150);
                    FlexMatReqVsIssue.set_ColWidth(1, 200);
                    FlexMatReqVsIssue.set_ColWidth(2, 250);
                    FlexMatReqVsIssue.set_ColWidth(3, 250);
                    FlexMatReqVsIssue.set_ColWidth(4, 250);
                    FlexMatReqVsIssue.set_ColWidth(5, 150);
                    FlexMatReqVsIssue.set_ColWidth(6, 250);
                    FlexMatReqVsIssue.set_ColWidth(7, 250);
                    FlexMatReqVsIssue.set_ColWidth(8, 150);
                    FlexMatReqVsIssue.set_ColWidth(9, 100);
                    FlexMatReqVsIssue.set_ColWidth(10, 100);
                    FlexMatReqVsIssue.set_ColWidth(11, 100);
                    FlexMatReqVsIssue.set_ColWidth(12, 100);


                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;
                        FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, true);
                        FlexMatReqVsIssue.set_RowOutlineLevel(FlexMatReqVsIssue.Rows - 1, 0);
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 0] = dt.Rows[i]["ItemCode"].ToString();
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 1] =SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                          //FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = dt.Rows[i]["issueQty"].ToString();
                        FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = Convert.ToDouble(dt.Rows[i]["WIPQty"]).ToString("F2");

                     
                        FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, true);
                        FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.LightCoral);
                        FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.Black);
                        if (dtL1.Rows.Count > 0)
                        {
                            var Results = from row in dtL1.AsEnumerable()
                                          where ((row.Field<string>("ItemCode") == dt.Rows[i]["ItemCode"].ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }
                            if (Found.Rows.Count > 0)
                            {
                                for (int k = 0; k < Found.Rows.Count; k++)
                                {


                                    FlexMatReqVsIssue.Rows = FlexMatReqVsIssue.Rows + 1;
                                    FlexMatReqVsIssue.set_IsSubtotal(FlexMatReqVsIssue.Rows - 1, true);
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 2] = Found.Rows[k]["JobCardNo"].ToString();
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 3] = Found.Rows[k]["ReqNo"].ToString();
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 4] = Found.Rows[k]["Product"].ToString();
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 5] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", Found.Rows[k]["Product"].ToString());
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 6] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Found.Rows[k]["Product"].ToString());
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 7] = Found.Rows[k]["IssueNo"].ToString();
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 8] = Convert.ToDouble(Found.Rows[k]["IssueQty"]).ToString("F2");
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 9] = Convert.ToDouble(Found.Rows[k]["WIPQty"]).ToString("F2");
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 10] = Convert.ToDouble(Found.Rows[k]["BalQty"]).ToString("F2");
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 11] = Convert.ToDouble(Found.Rows[k]["Wipweight"]).ToString("F2");
                                    FlexMatReqVsIssue[FlexMatReqVsIssue.Rows - 1, 12] = Convert.ToDouble(Found.Rows[k]["BalWeight"]).ToString("F2");
                                    FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, true);
                                    FlexMatReqVsIssue.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, FlexMatReqVsIssue.Rows - 1, 0, FlexMatReqVsIssue.Rows - 1, FlexMatReqVsIssue.Cols - 1, Color.DarkBlue);
                                    //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                                }
                            }
                                                   

                        }
                    }
                    j++;
                }

                //for (int i = 1; i < FlexMatReqVsIssue.Rows - 1; i++)
                //{
                //    if (FlexMatReqVsIssue.get_IsSubtotal(i) != true)
                //    {
                //        FlexMatReqVsIssue.set_IsCollapsed(i, true);
                //    }
                //}


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {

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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        
              
    }
}
