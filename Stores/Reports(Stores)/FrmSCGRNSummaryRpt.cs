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
    public partial class FrmSCGRNSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction ;
        DataTable dt = new DataTable();
       
       
      
        public FrmSCGRNSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                CmpGrnType.Text = "General";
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
                GrdGrnSumm.Cols.Count = 25;
                GrdGrnSumm.Rows.Count = 1;
                DataSet dt = new DataSet();
                DataSet dt1 = new DataSet();
                DataSet dtL1 = new DataSet();
                DataSet dtL2 = new DataSet();
                Cursor.Current = Cursors.WaitCursor;
                dt = BL.SelectSCGRNSummary(TxtLocCode.Text, TxtSubCode.Text, TxtItemCode.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess", TxtScGrnno.Text, CmpGrnType.Text);
                if (dt.Tables[0].Rows.Count > 0)
                {
                    Double a = 0.00, z = 0.00, d = 0.00, f = 0.00, g = 0.00, l = 0.00;
                    Cursor.Current = Cursors.WaitCursor;
                    GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdGrnSumm.Tree.Column = 0;
                    ////set merging, dragging and freezing permissions
                    GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

                    GrdGrnSumm[0, 0] = "SubContName";
                    GrdGrnSumm[0, 1] = "SCGRN No";
                    GrdGrnSumm[0, 2] = "SCGRN Date";
                    GrdGrnSumm[0, 3] = "Type";
                    GrdGrnSumm[0, 4] = "DC No";
                    GrdGrnSumm[0, 5] = "DC Date";
                    GrdGrnSumm[0, 6] = "Bill No";
                    GrdGrnSumm[0, 7] = "Bill Date";
                    GrdGrnSumm[0, 8] = "JobCard No";
                    GrdGrnSumm[0, 9] = "Ret.Item Code";
                    GrdGrnSumm[0, 10] = "Customer PartNo";
                    GrdGrnSumm[0, 11] = "Ret.Item Name";
                    GrdGrnSumm[0, 12] = "Ret.Qty";
                    GrdGrnSumm[0, 13] = "Excess Qty";
                    GrdGrnSumm[0, 14] = "Shortage Qty";
                    GrdGrnSumm[0, 15] = "UOM";
                    GrdGrnSumm[0, 16] = "Issue Item Code";
                    GrdGrnSumm[0, 17] = "Issue Item Name";
                    GrdGrnSumm[0, 18] = "Consumption Qty";
                    GrdGrnSumm[0, 19] = "UOM";
                    GrdGrnSumm[0, 20] = "PO No";
                    GrdGrnSumm[0, 21] = "Quantity";
                  
                    GrdGrnSumm[0, 22] = "Rate";
                    GrdGrnSumm[0, 23] = "Amount"; 
                    GrdGrnSumm[0, 24] = "Purchase Bill No";

                    //*** Level One ***//
                    int j = 0;
                    for (int i = 1; i <= dt.Tables[0].Rows.Count; i++)
                    {
                        GrdGrnSumm.Rows.Add();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 0] = dt.Tables[0].Rows[j]["SubContName"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 1] = dt.Tables[0].Rows[j]["SCGrnNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 2] = Convert.ToDateTime(dt.Tables[0].Rows[j]["SCGrnDate"]).ToString("dd/MM/yyyy");
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 3] = dt.Tables[0].Rows[j]["SCGrnType"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 4] = dt.Tables[0].Rows[j]["SCDcNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Tables[0].Rows[j]["SCDcDate"].ToString()))
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 5] = Convert.ToDateTime(dt.Tables[0].Rows[j]["SCDcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 5] = "";
                        }
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 6] = dt.Tables[0].Rows[j]["BillNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Tables[0].Rows[j]["BillDate"].ToString()))
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 7] = Convert.ToDateTime(dt.Tables[0].Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 7] = "";
                        }
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 8] = dt.Tables[0].Rows[j]["JobCardNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 9] = dt.Tables[0].Rows[j]["RetItemCode"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 10] = dt.Tables[0].Rows[j]["CustomerPartNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 11] = dt.Tables[0].Rows[j]["RetItemName"].ToString();
                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 12] = dt.Tables[0].Rows[j]["RecQuantity"].ToString();
                        if (dt.Tables[0].Rows[j]["RecQuantity"].ToString() != "")
                        {
                            d = d + Convert.ToDouble(dt.Tables[0].Rows[j]["RecQuantity"].ToString());
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 12] = dt.Tables[0].Rows[j]["RecQuantity"].ToString();
                        }
                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 13] = dt.Tables[0].Rows[j]["ExciseQty"].ToString();
                        if (dt.Tables[0].Rows[j]["ExciseQty"].ToString() != "")
                        {
                            f = f + Convert.ToDouble(dt.Tables[0].Rows[j]["ExciseQty"].ToString());
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 13] = dt.Tables[0].Rows[j]["ExciseQty"].ToString();
                        }
                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 14] = dt.Tables[0].Rows[j]["ShortageQty"].ToString();
                        if (dt.Tables[0].Rows[j]["ShortageQty"].ToString() != "")
                        {
                            g = g + Convert.ToDouble(dt.Tables[0].Rows[j]["ShortageQty"].ToString());
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 14] = dt.Tables[0].Rows[j]["ShortageQty"].ToString();
                            
                        }
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 15] = dt.Tables[0].Rows[j]["Uom"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 16] = dt.Tables[0].Rows[j]["IssueCode"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 17] = dt.Tables[0].Rows[j]["IssueName"].ToString();
                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 17] = dt.Tables[0].Rows[j]["RecQty"].ToString();
                        if (dt.Tables[0].Rows[j]["RecQty"].ToString() != "")
                        {
                            l = l + Convert.ToDouble(dt.Tables[0].Rows[j]["RecQty"].ToString());
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 18] = dt.Tables[0].Rows[j]["RecQty"].ToString();
                        }
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 19] = dt.Tables[0].Rows[j]["PurchaseUom"].ToString();
                       // GrdGrnSumm[GrdGrnSumm.Row - 1, 24] = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Tables[0].Rows[j]["SCGrnNo"].ToString());
                        String PBBillno = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Tables[0].Rows[j]["SCGrnNo"].ToString());
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 24] = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", PBBillno);
                       
                        
                        if (Convert.ToString(dt.Tables[0].Rows[j]["SCGrnType"].ToString()) == "Shearing")
                        {
                            //dt1 = BL.SelectSCGRNSummary(TxtLocCode.Text, dt.Rows[j]["SCGrnNo"].ToString(), dt.Rows[j]["RetItemCode"].ToString(), dt.Rows[j]["IssueCode"].ToString(), MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcessShearing");
                            if (dt.Tables[1].Rows.Count > 0)
                            {

                                var Results = from Row in dt.Tables[1].AsEnumerable()
                                              where Row.Field<string>("SCGrnNo") == Convert.ToString(dt.Tables[0].Rows[j]["SCGrnNo"]) &&
                                               Row.Field<string>("MaterialCode") == Convert.ToString(dt.Tables[0].Rows[j]["IssueCode"])
                                               &&
                                               Row.Field<string>("ItemCode") == Convert.ToString(dt.Tables[0].Rows[j]["RetItemCode"])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    for (int k = 0; k <= Found1.Rows.Count - 1; k++)
                                    {
                                        if (k != 0)
                                        {
                                            GrdGrnSumm.Rows.Add();
                                        }
                                        GrdGrnSumm[GrdGrnSumm.Row - 1, 20] = Found1.Rows[k]["PoNo"].ToString();
                                       
                                        if (Found1.Rows[k]["qty"].ToString() != "")
                                        {
                                            a = a + Convert.ToDouble(Found1.Rows[k]["qty"].ToString());
                                            GrdGrnSumm[GrdGrnSumm.Row - 1, 21] = Found1.Rows[k]["qty"].ToString();
                                        }
                                        GrdGrnSumm[GrdGrnSumm.Row - 1, 22] = Found1.Rows[k]["Rate"].ToString();
                                        Double aa = 0.00;
                                        if (Convert.ToString(GrdGrnSumm[GrdGrnSumm.Row - 1, 22]) == "")
                                        {
                                            aa = 0.00;
                                        }
                                        else
                                        {
                                            aa = Convert.ToDouble(GrdGrnSumm[GrdGrnSumm.Row - 1, 22]);
                                        }
                                      
                                        if (Found1.Rows[k]["qty"].ToString() != "")
                                        {
                                            z = z + (Convert.ToDouble(Found1.Rows[k]["qty"].ToString()) * aa);
                                            GrdGrnSumm[GrdGrnSumm.Row - 1, 23] = (Convert.ToDouble(Found1.Rows[k]["qty"].ToString()) * aa).ToString();
                                        }
                                    }
                                    int c = GrdGrnSumm.Rows.Count;
                                    GrdGrnSumm[c - 1, 9] = "Total";
                                    GrdGrnSumm[c - 1, 21] = a.ToString("0.00");
                                    GrdGrnSumm[c - 1, 23] = z.ToString("0.00");
                                }


                            }
                        }
                        else
                        {

                            // dt1 = BL.SelectSCGRNSummary(TxtLocCode.Text, dt.Rows[j]["SCGrnNo"].ToString(), dt.Rows[j]["RetItemCode"].ToString(), dt.Rows[j]["JobCardNo"].ToString(), MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess1");
                            if (dt.Tables[2].Rows.Count > 0)
                            {
                                var Results = from Row in dt.Tables[2].AsEnumerable()
                                              where Row.Field<string>("SCGrnNo") == Convert.ToString(dt.Tables[0].Rows[j]["SCGrnNo"]) &&
                                             Row.Field<string>("JobCardNo") == Convert.ToString(dt.Tables[0].Rows[j]["JobCardNo"])
                                             &&
                                             Row.Field<string>("RetItemCode") == Convert.ToString(dt.Tables[0].Rows[j]["RetItemCode"])
                                              &&
                                               Row.Field<decimal>("RecQuantity") == Convert.ToDecimal(dt.Tables[0].Rows[j]["RecQuantity"])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    for (int k = 0; k <= Found1.Rows.Count - 1; k++)
                                    {
                                        if (k != 0)
                                        {
                                            GrdGrnSumm.Rows.Add();
                                        }

                                        GrdGrnSumm[GrdGrnSumm.Row - 1, 20] = Found1.Rows[k]["PoNo"].ToString();
                                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 19] = Found1.Rows[k]["RecQuantity"].ToString();
                                        if (Found1.Rows[k]["RecQuantity"].ToString() != "")
                                        {
                                            a = a + Convert.ToDouble(Found1.Rows[k]["RecQuantity"].ToString());
                                            GrdGrnSumm[GrdGrnSumm.Row - 1, 21] = Found1.Rows[k]["RecQuantity"].ToString();
                                        }
                                        // GrdGrnSumm[GrdGrnSumm.Row - 1, 18] = SW.SWGet_NameTwo("Rate", "ViwSCPOAMD", "PoNo", dt1.Rows[k]["PoNo"].ToString(), "Retitemecode", dt.Rows[j]["RetItemCode"].ToString());
                                        GrdGrnSumm[GrdGrnSumm.Row - 1, 22] = Found1.Rows[k]["Rate"].ToString();
                                        //if (Found1.Rows[k]["qty"].ToString() != "")
                                        //{
                                        //    a = a + Convert.ToDouble(Found1.Rows[k]["qty"].ToString());
                                        //    GrdGrnSumm[GrdGrnSumm.Row - 1, 20] = Found1.Rows[k]["qty"].ToString();
                                        //}
                                        Double aa = 0.00;
                                        if (Convert.ToString(GrdGrnSumm[GrdGrnSumm.Row - 1, 22]) == "")
                                        {
                                            aa = 0.00;
                                        }
                                        else
                                        {
                                            aa = Convert.ToDouble(GrdGrnSumm[GrdGrnSumm.Row - 1, 22]);
                                        }

                                        //GrdGrnSumm[GrdGrnSumm.Row - 1, 21] = (Convert.ToDouble(Found1.Rows[k]["RecQuantity"].ToString()) * aa).ToString();
                                        if (Found1.Rows[k]["RecQuantity"].ToString() != "")
                                        {
                                            z = z + (Convert.ToDouble(Found1.Rows[k]["RecQuantity"].ToString()) * aa);
                                            GrdGrnSumm[GrdGrnSumm.Row - 1, 23] = (Convert.ToDouble(Found1.Rows[k]["RecQuantity"].ToString()) * aa).ToString();
                                        }
                                    }
                                    int c = GrdGrnSumm.Rows.Count;
                                    GrdGrnSumm[c - 1, 9] = "Total";
                                    GrdGrnSumm[c - 1, 21] = a.ToString("0.00");
                                    GrdGrnSumm[c - 1, 23] = z.ToString("0.00");
                                }

                            }
                        }
                        //GrdGrnSumm[i, 3] = dt.Rows[j]["RetQuantity"].ToString();
                        j++;
                    }
                    GrdGrnSumm.Rows[0].AllowMerging = true;
                    GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    GrdGrnSumm.AutoSizeCols();
                     int n = GrdGrnSumm.Rows.Count;
                    GrdGrnSumm[n - 1, 12] = d.ToString("0.00");
                    GrdGrnSumm[n - 1, 13] = f.ToString("0.00");
                    GrdGrnSumm[n - 1, 14] = g.ToString("0.00");
                    GrdGrnSumm[n - 1, 18] = l.ToString("0.00");
                    // GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                    //  for (int c = 11; c < GrdGrnSumm.Cols.Count; c++)
                    //{
                    //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 12);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 16);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 17);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 19);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 21);
                    //}



                    //GrdGrnSumm.AutoSizeCols();
                    //GrdGrnSumm.Rows[0].AllowMerging = true;
                    //GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    // //GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    // GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                    ////for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                    //{
                    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 4, "Current Month");
                    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 5, "Difference Current Month vs DecN1");
                    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 6, "Purchasing Price Index");
                    // GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 0, 7);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 10);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                    //     GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}
                    //FlexMatReqVsIssue.Refresh();
                }
                else
                {
                    MessageBox.Show("No Records Found", SW.strCompanyName);
                    Cursor.Current = Cursors.Default;
                }
                ////subtotal1();
                ////Cursor.Current = Cursors.Default;
                ////GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 7, "RwQty");
                //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 1, 7, "RecQuantity");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                Cursor.Current = Cursors.Default;
            }
        }
        private void subtotal1()
        {
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Clear);
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 4, "OT Estimate");
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 7, "Working Hours");
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Actual OT");

            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 11, "Total Qty");
            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 12, "Total Qty");

            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 15, "Total Qty");
            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 17, "Total Qty");
            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 18, "Total Qty");
            GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, -1, 21, "Total Qty");
            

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
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "SubContractor GRN")
                {
                    switch (_strOpt)
                    {
                        case "SubContractor":
                            if (CmpGrnType.Text == "General")
                            {
                                string string4 = "Select Distinct SubContCode,SubContName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where  A.SCGrnNo=B.SCGrnNo AND A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";

                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string4, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else if (CmpGrnType.Text == "Shearing")
                            {
                                string string4 = "Select Distinct SubContCode,SubContName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where  A.SCGrnNo=B.SCGrnNo AND A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string4, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else if (CmpGrnType.Text == "Warehouse")
                            {
                                string string4 = "Select Distinct SubContCode,SubContName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where  A.SCGrnNo=B.SCGrnNo AND A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";

                                }

                                if (TxtItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string4, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                string string4 = "Select Distinct SubContCode,SubContName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where  A.SCGrnNo=B.SCGrnNo AND A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";

                                }
                                if (TxtIssItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";

                                }

                                if (TxtItemCode.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";

                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string4 = string4 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                               
                                SW.SWComSearch(string4, "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            break;

                        case "IssueItem":

                            if (CmpGrnType.Text == "General")
                            {
                                string string3 = "Select Distinct c.IssueCode,c.IssueName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where a.SCGrnNo=b.SCGrnNo and  b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo   and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }

                                if (TxtSubCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string3, "IssueItem", "c.IssueCode", "c.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else 
                            {
                                string string3 = "Select Distinct c.IssueCode,c.IssueName from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where a.SCGrnNo=b.SCGrnNo and  b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo   and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }

                                if (TxtSubCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtScGrnno.Text != "")
                                {
                                    string3 = string3 + "and" + " " + "a.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }

                                SW.SWComSearch(string3, "IssueItem", "c.IssueCode", "c.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            break;

                        case "Item":
                            if (CmpGrnType.Text == "General")
                            {
                                string string2 = "Select Distinct a.RetItemCode,a.RetItemName,e.CustomerPartNo from Tbl_ScGrnDt a,TBL_SCGRNHD b,Tbl_SCGrnDc c,Tbl_FlowProcessDt d,tbl_itemhd e where a.SCGrnNo=b.SCGrnNo and b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo  and a.RetItemCode=c.RetItemCode and c.RetItemCode=d.RetItemCode and d.ItemCode=e.ItemCode  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                                if (TxtLocCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";
                                }
                                if (TxtSubCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }

                                if (TxtScGrnno.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string2, "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "e.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else  if (CmpGrnType.Text == "Shearing")
                            {
                                string string2 = "Select Distinct a.RetItemCode,a.RetItemName,e.CustomerPartNo from Tbl_ScGrnDt a,TBL_SCGRNHD b,Tbl_FlowProcessDt d,tbl_itemhd e where a.SCGrnNo=b.SCGrnNo   and a.RetItemCode=d.RetItemCode  and d.ItemCode=e.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                                if (TxtLocCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                             
                                if (TxtSubCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }

                                if (TxtScGrnno.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string2, "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "e.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmpGrnType.Text == "Warehouse")
                            {
                                string string2 = "Select Distinct a.RetItemCode,a.RetItemName,e.CustomerPartNo from Tbl_ScGrnDt a,TBL_SCGRNHD b,Tbl_FlowProcessDt d,tbl_itemhd e where a.SCGrnNo=b.SCGrnNo   and a.RetItemCode=d.RetItemCode  and d.ItemCode=e.ItemCode and b.AccYear='" + MdlAuto.StrAccYear + "' and b.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                                if (TxtLocCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                               
                                if (TxtSubCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }

                                if (TxtScGrnno.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string2, "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "e.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                string string2 = "Select Distinct a.RetItemCode,a.RetItemName,e.CustomerPartNo from Tbl_ScGrnDt a,TBL_SCGRNHD b,Tbl_SCGrnDc c,Tbl_FlowProcessDt d,tbl_itemhd e where a.SCGrnNo=b.SCGrnNo and b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo  and a.RetItemCode=c.RetItemCode and c.RetItemCode=d.RetItemCode and d.ItemCode=e.ItemCode  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                                if (TxtLocCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";
                                }
                                if (TxtSubCode.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }

                                if (TxtScGrnno.Text != "")
                                {

                                    string2 = string2 + "and" + " " + "b.SCGrnNo=" + "'" + TxtScGrnno.Text + "'";
                                }
                             
                                SW.SWComSearch(string2, "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "e.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                          
                            break;
                        case "SCGRNNO":
                            if (CmpGrnType.Text == "General")
                            {
                            string string1 = "Select Distinct a.SCGrnNo,a.SCGrnDate from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where a.SCGrnNo=b.SCGrnNo and b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                            if (TxtLocCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtIssItemCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";
                            }
                            if (TxtSubCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (CmpGrnType.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                            }
                            SW.SWComSearch(string1, "SCGRNNO", "a.SCGrnNo", "a.SCGrnDate", this, "where", "SC GrnNo", "SC GrnDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmpGrnType.Text == "Shearing")
                            {
                                string string1 = "Select Distinct a.SCGrnNo,a.SCGrnDate from TBL_SCGRNHD a,Tbl_ScGrnDt b where a.SCGrnNo=b.SCGrnNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                               
                                if (TxtSubCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string1, "SCGRNNO", "a.SCGrnNo", "a.SCGrnDate", this, "where", "SC GrnNo", "SC GrnDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          
                            }
                            else if (CmpGrnType.Text == "Warehouse")
                            {
                                string string1 = "Select Distinct a.SCGrnNo,a.SCGrnDate from TBL_SCGRNHD a,Tbl_ScGrnDt b where a.SCGrnNo=b.SCGrnNo   and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }

                                if (TxtSubCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                if (CmpGrnType.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.SCGrnType=" + "'" + CmpGrnType.Text + "'";
                                }
                                SW.SWComSearch(string1, "SCGRNNO", "a.SCGrnNo", "a.SCGrnDate", this, "where", "SC GrnNo", "SC GrnDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }
                            else 
                            {
                                string string1 = "Select Distinct a.SCGrnNo,a.SCGrnDate from TBL_SCGRNHD a,Tbl_ScGrnDt b,Tbl_SCGrnDc c where a.SCGrnNo=b.SCGrnNo and b.SCGrnNo=c.SCGrnNo and c.SCGrnNo=a.SCGrnNo  and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                                if (TxtLocCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                                }
                                if (TxtIssItemCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "c.IssueCode=" + "'" + TxtIssItemCode.Text + "'";
                                }
                                if (TxtSubCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    string1 = string1 + "and" + " " + "b.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                               
                                SW.SWComSearch(string1, "SCGRNNO", "a.SCGrnNo", "a.SCGrnDate", this, "where", "SC GrnNo", "SC GrnDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            }

                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    }
                }
                else if (CmbType.Text == "Production GRN")
                {
                    switch (_strOpt)
                    {
                        case "SubContractor":
                            string string4 = "Select Distinct a.VendorCode,a.PartyName from viwprdGrnRpt a where A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                            if (TxtLocCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtIssItemCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.issueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                            }
                            //if (TxtSubCode.Text != "")
                            //{
                            //    string4 = string4 + "and" + " " + "a.SubContCode=" + "'" + TxtSubCode.Text + "'";
                            //}
                            if (TxtItemCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtScGrnno.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.ProductionGrnNo=" + "'" + TxtScGrnno.Text + "'";
                            }
                            SW.SWComSearch(string4, "SubContractor", "a.VendorCode", "a.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssItemCode.Text == "")
                            //{
                            //    SW.SWComSearch("Select Distinct SubContCode,SubContName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssItemCode.Text == "")
                            //{
                            //    SW.SWComSearch("Select Distinct SubContCode,SubContName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and a.RetItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtIssItemCode.Text != "")
                            ////{
                            //    SW.SWComSearch("Select Distinct SubContCode,SubContName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and a.IssueCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtIssItemCode.Text != "")
                            //{
                            //    SW.SWComSearch("Select Distinct SubContCode,SubContName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and a.RetItemCode = '" + TxtItemCode.Text + "' and a.IssueCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractor", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}

                            break;

                        case "IssueItem":

                            string string3 = "Select Distinct a.issueItemCode,a.CustomerPartNo,a.ItemName from viwprdGrnRpt a where   A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                            if (TxtLocCode.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            //if (TxtIssItemCode.Text != "")
                            //{
                            //    string3 = string3 + "and" + " " + "a.IssueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                            //}
                            if (TxtSubCode.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.VendorCode=" + "'" + TxtSubCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            if (TxtScGrnno.Text != "")
                            {
                                string3 = string3 + "and" + " " + "a.ProductionGrnNo=" + "'" + TxtScGrnno.Text + "'";
                            }
                            SW.SWComSearch(string3, "IssueItem", "a.issueItemCode", "a.CustomerPartNo", this, "where", "IssueItem Code", "Customer PartNo", "Asc", "a.ItemName", "IssueItem Name", "", "", "", "", "", "", "", "", "", 0, "");
                            //if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSup.Text == "")
                            //{
                            //    SW.SWComSearch("Select Distinct IssueCode,IssueName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "a.IssueCode", "a.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSup.Text == "")
                            //{
                            //    SW.SWComSearch("Select Distinct IssueCode,IssueName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and a.RetItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "a.IssueCode", "a.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSup.Text != "")
                            //{
                            //    SW.SWComSearch("Select Distinct IssueCode,IssueName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "IssueItem", "a.IssueCode", "a.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSup.Text != "")
                            //{
                            //    SW.SWComSearch("Select Distinct IssueCode,IssueName from ViwSCGRNSummaryRpt a where A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and a.RetItemCode = '" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "'", "IssueItem", "a.IssueCode", "a.IssueName", this, "where", "IssueItem Code", "IssueItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            break;

                        case "Item":

                            string string2 = "Select Distinct a.ItemCode,a.ItemName,a.CustomerPartNo from viwprdGrnRpt a  where  A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                            if (TxtLocCode.Text != "")
                            {
                                string2 = string2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtIssItemCode.Text != "")
                            {
                                string2 = string2 + "and" + " " + "a.issueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                            }
                            if (TxtSubCode.Text != "")
                            {
                                string2 = string2 + "and" + " " + "a.VendorCode=" + "'" + TxtSubCode.Text + "'";
                            }
                            //if (TxtItemCode.Text != "")
                            //{
                            //    string2 = string2 + "and" + " " + "a.RetItemCode=" + "'" + TxtItemCode.Text + "'";
                            //}
                            if (TxtScGrnno.Text != "")
                            {
                                string2 = string2 + "and" + " " + "a.ProductionGrnNo=" + "'" + TxtScGrnno.Text + "'";
                            }
                            SW.SWComSearch(string2, "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //if (TxtLocCode.Text != "" && TxtIssItemCode.Text == "" && TxtSup.Text == "")
                            //{
                            //    SW.SWComSearch(" Select Distinct a.RetItemCode,a.RetItemName,b.CustomerPartNo from ViwSCGRNSummaryRpt a,ViwItemAllDetails b  where a.RetItemCode=b.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text != "" && TxtSup.Text == "")
                            //{
                            //    SW.SWComSearch("Select Distinct a.RetItemCode,a.RetItemName,b.CustomerPartNo from ViwSCGRNSummaryRpt a ,ViwItemAllDetails b  where a.RetItemCode=b.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and a.IssueCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text == "" && TxtSup.Text != "")
                            //{
                            //    SW.SWComSearch("Select Distinct a.RetItemCode,a.RetItemName,b.CustomerPartNo from ViwSCGRNSummaryRpt a ,ViwItemAllDetails b  where a.RetItemCode=b.ItemCode and A.LocationCode  = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocCode.Text != "" && TxtIssItemCode.Text != "" && TxtSup.Text != "")
                            //{
                            //    SW.SWComSearch("Select Distinct a.RetItemCode,a.RetItemName,b.CustomerPartNo from ViwSCGRNSummaryRpt a ,ViwItemAllDetails b  where a.RetItemCode=b.ItemCode and A.LocationCode = '" + TxtLocCode.Text + "' and A.SubContCode = '" + TxtSubCode.Text + "' and a.IssueItemCode = '" + TxtIssItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "a.RetItemCode", "a.RetItemName", this, "where", "Item Code", "Item Name ", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            break;
                        case "SCGRNNO":
                            string string1 = "Select Distinct a.ProductionGrnNo,a.ProductionGrnDate from viwprdGrnRpt a  where A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";

                            if (TxtLocCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                            }
                            if (TxtIssItemCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.issueItemCode=" + "'" + TxtIssItemCode.Text + "'";
                            }
                            if (TxtSubCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.VendorCode=" + "'" + TxtSubCode.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                string1 = string1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(string1, "SCGRNNO", "a.ProductionGrnNo", "a.ProductionGrnDate", this, "where", "Production GrnNo", "Production GrnDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                        case "Location":
                            SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocCode.Text = FrmView.listvar;
                    TxtLocName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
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
                case "SCGRNNO":
                    TxtScGrnno.Text = FrmView.listvar;
                    
                    break;             
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "SubContractor GRN")
                {
                    if (TxtLocCode.Text != "")
                    {
                        LoadReport(TxtItemCode.Text);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
                        TxtLocCode.Focus();
                        return;
                    }
                }
                else
                {
                    if (TxtLocCode.Text != "")
                    {
                        LoadReport1(TxtItemCode.Text);
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
                        TxtLocCode.Focus();
                        return;
                    }
                }
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                return;
            }
        }

        public void LoadReport1(string ItemCode)
        {
            try
            {
                GrdGrnSumm.Cols.Count = 15;
                GrdGrnSumm.Rows.Count = 1;
                DataSet dt = new DataSet();
                DataSet dt1 = new DataSet();
                DataSet dtL1 = new DataSet();
                DataSet dtL2 = new DataSet();
                Cursor.Current = Cursors.WaitCursor;
                dt = BL.SelectPRODUCTIONGRNSummary(TxtLocCode.Text, TxtSubCode.Text, TxtItemCode.Text, TxtIssItemCode.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcess", TxtScGrnno.Text);
                if (dt.Tables[0].Rows.Count > 0)
                {

                    //Cursor.Current = Cursors.WaitCursor;
                    //GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdGrnSumm.Tree.Column = 0;
                    //GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    //GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                    //GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

                    GrdGrnSumm[0, 0] = "SubContName";
                    GrdGrnSumm[0, 1] = "ProductionGRN No";
                    GrdGrnSumm[0, 2] = "ProductionGRN Date";
                    GrdGrnSumm[0, 3] = "JobCard No";
                    GrdGrnSumm[0, 4] = "Gate InwardNo";
                    GrdGrnSumm[0, 5] = "Dc No";
                    GrdGrnSumm[0, 6] = "Dc Date";
                    GrdGrnSumm[0, 7] = "Item Code";
                    GrdGrnSumm[0, 8] = "Customer PartNo";
                    GrdGrnSumm[0, 9] = "Item Name";
                    GrdGrnSumm[0, 10] = "Issue ItemCode";
                    GrdGrnSumm[0, 11] = "Return Qty";
                    GrdGrnSumm[0, 12] = "Issue Qty";
                    GrdGrnSumm[0, 13] = "Stock Qty";
                    GrdGrnSumm[0, 14] = "Need Qty";
                  

                    //*** Level One ***//
                    int j = 0;
                    for (int i = 1; i <= dt.Tables[0].Rows.Count; i++)
                    {
                        GrdGrnSumm.Rows.Add();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 0] = dt.Tables[0].Rows[j]["PartyName"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 1] = dt.Tables[0].Rows[j]["ProductionGrnNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 2] = Convert.ToDateTime(dt.Tables[0].Rows[j]["ProductionGrnDate"]).ToString("dd/MM/yyyy");
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 3] = dt.Tables[0].Rows[j]["JobCardNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 4] = dt.Tables[0].Rows[j]["GateInwardNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 5] = dt.Tables[0].Rows[j]["DCNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Tables[0].Rows[j]["DCDate"].ToString()))
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 6] = Convert.ToDateTime(dt.Tables[0].Rows[j]["DCDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[GrdGrnSumm.Row - 1, 6] = "";
                        }
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 7] = dt.Tables[0].Rows[j]["ItemCode"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 8] = dt.Tables[0].Rows[j]["CustomerPartNo"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 9] = dt.Tables[0].Rows[j]["ItemName"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 10] = dt.Tables[0].Rows[j]["issueItemCode"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 11] = dt.Tables[0].Rows[j]["ReturnQty"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 12] = dt.Tables[0].Rows[j]["IssueQty"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 13] = dt.Tables[0].Rows[j]["StockQty"].ToString();
                        GrdGrnSumm[GrdGrnSumm.Row - 1, 14] = dt.Tables[0].Rows[j]["NeedQty"].ToString();
                  
                       j++;
                    }
                    //SW.SWRowHeaderNocomp(GrdGrnSumm);
                    GrdGrnSumm.AutoSizeCols();
                    GrdGrnSumm.Cols[0].AllowMerging = true;
                    for (int c = 11; c < GrdGrnSumm.Cols.Count; c++)
                    {
                        GrdGrnSumm.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
                else
                {
                    MessageBox.Show("No Records Found", SW.strCompanyName);
                    Cursor.Current = Cursors.Default;
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
                Cursor.Current = Cursors.Default;
            }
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
            TxtIssItemCode.Clear();
            TxtIssItemName.Clear();
            TxtScGrnno.Clear();
            CmpGrnType.SelectedIndex = -1;
            CmbType.SelectedIndex = -1;
            GrdGrnSumm.Cols.Count = 7;
            GrdGrnSumm.Rows.Count = 1; 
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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
                Callsearch("SubContractor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                FrmV.Show(this);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubContractor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSubCode.Clear();
                    TxtSup.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubContractor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSup.Clear();
                TxtSubCode.Clear();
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
                Callsearch("IssueItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                FrmV.Show(this);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtIssItemName.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtIssItemName.Clear();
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
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                FrmV.Show(this);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtIssItemCode.Clear();
                TxtSub.Clear();
                TxtSubName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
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

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtScGrnno_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                Callsearch("SCGRNNO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location should not empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }

        private void TxtScGrnno_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SCGRNNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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

        private void TxtScGrnno_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SCGRNNO");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCGRNSUM");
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

        private void CmpGrnType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmpGrnType.Text == "Shearing" || CmpGrnType.Text == "Warehouse")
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(CmbType.Text == "SubContractor GRN")
            {
                label4.Visible = true;
                CmpGrnType.Visible = true;
                CmpGrnType.Text = "General";
            }
            
            else
            {
                label4.Visible = false;
                CmpGrnType.Visible = false;
            }
        }
   
    }
}
