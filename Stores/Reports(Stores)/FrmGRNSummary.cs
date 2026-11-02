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
    public partial class FrmGRNSummary : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        String Gateinward = "";
        //SqlConnection con;
      
       // SqlCommand cmd;
        public FrmGRNSummary()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMatReqVsIssue_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdGrnSumm.Rows.Count = 1;
                TxtAccountYear.Text = SW.AccountYear();
                // CmbExport.Text = "Excel"; 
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
                GrdGrnSumm.Cols.Count = 21;
                GrdGrnSumm.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtPo = new DataTable();
                DataTable dtL2 = new DataTable();
                Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                if (Gateinward == "YES")
                {
                    MdlAuto.Gateinward = 1;
                }
                else
                {
                    MdlAuto.Gateinward = 0;
                }
                if (MdlAuto.Gateinward == 1)
                {
                    dt = BL.SelectGRNSummary(TxtLocCode.Text, TxtGrnNo.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess", TxtSubgroupcode.Text, txtMaterial.Text);
                }
                else
                {
                    dt = BL.SelectGRNSummary(TxtLocCode.Text, TxtGrnNo.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcessPo", TxtSubgroupcode.Text, txtMaterial.Text);
                }
                if (dt.Rows.Count > 0)
                {
                    GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGrnSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdGrnSumm.Tree.Column = 0;
                    GrdGrnSumm.Cols.Frozen = 4;
                    //set merging, dragging and freezing permissions
                    GrdGrnSumm.AllowMerging = AllowMergingEnum.Free;
                    GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;

                    GrdGrnSumm[0, 0] = "GRN No";
                    GrdGrnSumm[0, 1] = "GRN Date";
                    GrdGrnSumm[0, 2] = "Customer Part No";
                    GrdGrnSumm[0, 3] = "DC No";
                    GrdGrnSumm[0, 4] = "DC Date";
                    GrdGrnSumm[0, 5] = "Bill No";
                    GrdGrnSumm[0, 6] = "Bill Date";
                    GrdGrnSumm[0, 7] = "Supplier Code";
                    GrdGrnSumm[0, 8] = "Supplier Name";
                    GrdGrnSumm[0, 9] = "Item Code";
                    GrdGrnSumm[0, 10] = "Item Name";
                    GrdGrnSumm[0, 11] = "Advised Qty";
                    GrdGrnSumm[0, 12] = "Received Qty";
                    GrdGrnSumm[0, 13] = "Shortage Qty";
                    GrdGrnSumm[0, 14] = "UOM";
                    GrdGrnSumm[0, 15] = "Rate";
                    GrdGrnSumm[0, 16] = "Conversion Qty";
                    GrdGrnSumm[0, 17] = "Value";
                    GrdGrnSumm[0, 18] = "GRNValue";
                    GrdGrnSumm[0, 19] = "PO No";
                    GrdGrnSumm[0, 20] = "Purchase Bill No";
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {

                        GrdGrnSumm.Rows.Add();
                        GrdGrnSumm[i, 0] = dt.Rows[j]["GrnNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["GrnDate"].ToString()))
                        {
                            GrdGrnSumm[i, 1] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 1] = "";
                        }
                        GrdGrnSumm[i, 2] = dt.Rows[j]["CustomerPartNo"].ToString();
                        GrdGrnSumm[i, 3] = dt.Rows[j]["DcNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["DcDate"].ToString()))
                        {
                            GrdGrnSumm[i, 4] = Convert.ToDateTime(dt.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 4] = "";
                        }
                        GrdGrnSumm[i, 5] = dt.Rows[j]["BillNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Rows[j]["BillDate"].ToString()))
                        {
                            GrdGrnSumm[i, 6] = Convert.ToDateTime(dt.Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 6] = "";
                        }
                       


                        GrdGrnSumm[i, 7] = dt.Rows[j]["SupplierCode"].ToString();
                        GrdGrnSumm[i, 8] = dt.Rows[j]["SupplierName"].ToString();
                        GrdGrnSumm[i, 9] = dt.Rows[j]["ItemCode"].ToString();
                        GrdGrnSumm[i, 10] = dt.Rows[j]["ItemName"].ToString();
                        GrdGrnSumm[i, 11] = dt.Rows[j]["AdvisedQty"].ToString();
                        GrdGrnSumm[i, 12] = dt.Rows[j]["ReceivedQty"].ToString();
                        GrdGrnSumm[i, 13] = dt.Rows[j]["ShortageQty"].ToString();
                        GrdGrnSumm[i, 14] = dt.Rows[j]["Uom"].ToString();
                        GrdGrnSumm[i, 15] = dt.Rows[j]["Rate"];
                        GrdGrnSumm[i, 16] = dt.Rows[j]["ConversionQty"];
                        GrdGrnSumm[i, 17] = Convert.ToDouble(dt.Rows[j]["Value"]).ToString("F2");
                        GrdGrnSumm[i, 18] = dt.Rows[j]["GRNvalue"];
                       // GrdGrnSumm[i, 20] = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Rows[j]["GrnNo"].ToString());
                        String PBBillno = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Rows[j]["GrnNo"].ToString());
                        GrdGrnSumm[i, 20] = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", PBBillno);

                        dtPo = BL.SelectGRNSummary("", dt.Rows[j]["GrnNo"].ToString(), TxtSuppCode.Text, dt.Rows[j]["ItemCode"].ToString(), TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "PO", TxtSubgroupcode.Text,txtMaterial.Text);
                        String PO = "";
                        if (dtPo.Rows.Count > 0)
                        {
                            for (int K = 0; K <= dtPo.Rows.Count-1; K++)
                            {
                                if (K==0)
                                {
                                    PO = dtPo.Rows[K]["PONO"].ToString();
                                }
                                else
                                {
                                    PO = PO + "," + dtPo.Rows[K]["PONO"].ToString();
                                }
                            }
                        }
                        GrdGrnSumm[i, 19] = PO;
                        j++;
                    }


                    GrdGrnSumm.Rows[0].AllowMerging = true;
                    GrdGrnSumm.Cols[18].AllowMerging = true;
                    GrdGrnSumm.Cols[19].AllowMerging = true;
                    GrdGrnSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    GrdGrnSumm.AutoSizeCols();
                    //GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                    //for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                    //{
                    //    //GrdGrnSumm.Rows.Add();
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 12);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                    //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.AboveData;
                    //}
                    //var lastRow = GrdGrnSumm.Rows[GrdGrnSumm.Rows.Count - 3];
                    //lastRow.Visible = false;
                    //FlexMatReqVsIssue.Refresh();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadReportDetailed()
        {
            try
            {
                GrdGrnSumm.Cols.Count = 19;
                GrdGrnSumm.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectGRNSummary(TxtLocCode.Text, TxtGrnNo.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess", TxtSubgroupcode.Text,txtMaterial.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGrnSumm.Tree.Style = TreeStyleFlags.None;
                
                    //set merging, dragging and freezing permissions
                    GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;
                    GrdGrnSumm[0, 0] = "SL No";
                    GrdGrnSumm[0, 1] = "GRN No";
                    GrdGrnSumm[0, 2] = "GRN Date";
                    GrdGrnSumm[0, 3] = "DC No";
                    GrdGrnSumm[0, 4] = "DC Date";
                    GrdGrnSumm[0, 5] = "Bill No";
                    GrdGrnSumm[0, 6] = "Bill Date";
                    GrdGrnSumm[0, 7] = "Supplier Code";
                    GrdGrnSumm[0, 8] = "Supplier Name";
                    GrdGrnSumm[0, 9] = "Item Code";
                    GrdGrnSumm[0, 10] = "Item Name";
                    GrdGrnSumm[0, 11] = "Advised Qty";
                    GrdGrnSumm[0, 12] = "Received Qty";
                    GrdGrnSumm[0, 13] = "Shortage Qty";
                    GrdGrnSumm[0, 14] = "UOM";
                    GrdGrnSumm[0, 15] = "Rate";
                    GrdGrnSumm[0, 16] = "Conversion Qty";
                    GrdGrnSumm[0, 17] = "Value";
                    GrdGrnSumm[0, 18] = "Purchase Bill No";

                    GrdGrnSumm.Cols[0].Width = 75;
                    GrdGrnSumm.Cols[1].Width = 130;
                    GrdGrnSumm.Cols[2].Width = 75;
                    GrdGrnSumm.Cols[3].Width = 75;
                    GrdGrnSumm.Cols[4].Width = 75;
                    GrdGrnSumm.Cols[5].Width = 75;
                    GrdGrnSumm.Cols[6].Width = 75;
                    GrdGrnSumm.Cols[7].Width = 120;
                    GrdGrnSumm.Cols[8].Width = 200;
                    GrdGrnSumm.Cols[9].Width = 100;
                    GrdGrnSumm.Cols[10].Width = 200;
                    GrdGrnSumm.Cols[11].Width = 100;
                    GrdGrnSumm.Cols[12].Width = 100;
                    GrdGrnSumm.Cols[13].Width = 100;
                    GrdGrnSumm.Cols[14].Width = 50;
                    GrdGrnSumm.Cols[15].Width = 100;
                    GrdGrnSumm.Cols[16].Width = 100;
                    GrdGrnSumm.Cols[17].Width = 100;
                    GrdGrnSumm.Cols[18].Width = 100;

                    //*** Level One ***//
                    int j = 0;
                    Double AdvisedQty = 0.00, ReceivedQty = 0.00, ShortageQty = 0.00, ConversionQty = 0.00, Value = 0.00;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdGrnSumm.Rows.Add();
                        GrdGrnSumm[i, 1] = dt.Rows[j]["GrnNo"].ToString();
                        GrdGrnSumm[i, 2] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                        GrdGrnSumm[i, 3] = dt.Rows[j]["DcNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["DcDate"].ToString()))
                        {
                            GrdGrnSumm[i, 4] = Convert.ToDateTime(dt.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 4] = "";
                        }
                        GrdGrnSumm[i, 5] = dt.Rows[j]["BillNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Rows[j]["BillDate"].ToString()))
                        {
                            GrdGrnSumm[i, 6] = Convert.ToDateTime(dt.Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 6] = "";
                        }
                        GrdGrnSumm[i, 7] = dt.Rows[j]["SupplierCode"].ToString();
                        GrdGrnSumm[i, 8] = dt.Rows[j]["SupplierName"].ToString();
                        GrdGrnSumm[i, 9] = dt.Rows[j]["ItemCode"].ToString();
                        GrdGrnSumm[i, 10] = dt.Rows[j]["ItemName"].ToString();
                        GrdGrnSumm[i, 11] = dt.Rows[j]["AdvisedQty"].ToString();
                        GrdGrnSumm[i, 12] = dt.Rows[j]["ReceivedQty"].ToString();
                        GrdGrnSumm[i, 13] = dt.Rows[j]["ShortageQty"].ToString();
                        GrdGrnSumm[i, 14] = dt.Rows[j]["Uom"].ToString();
                        GrdGrnSumm[i, 15] = dt.Rows[j]["Rate"];
                        GrdGrnSumm[i, 16] = dt.Rows[j]["ConversionQty"];
                        GrdGrnSumm[i, 17] = Convert.ToDouble(dt.Rows[j]["Value"]).ToString("F2");
                        String PBBillno = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Rows[j]["GrnNo"].ToString());
                        GrdGrnSumm[i, 18] = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", PBBillno);
                        AdvisedQty = AdvisedQty + Convert.ToDouble(dt.Rows[j]["AdvisedQty"].ToString());
                        ReceivedQty = ReceivedQty + Convert.ToDouble(dt.Rows[j]["ReceivedQty"].ToString());
                        ShortageQty = ShortageQty + Convert.ToDouble(dt.Rows[j]["ShortageQty"].ToString());
                        ConversionQty = ConversionQty + Convert.ToDouble(dt.Rows[j]["ConversionQty"].ToString());
                        Value = Value + Convert.ToDouble(dt.Rows[j]["Value"].ToString());
                        j++;
                    }
                    SW.SWRowHeaderNocomp(GrdGrnSumm);

                    //int k = 0;
                    //k = GrdGrnSumm.Rows.Count;
                    //GrdGrnSumm.Rows.Add();
                    //GrdGrnSumm.Rows[k - 1].StyleNew.BackColor = Color.LightGray;
                    //GrdGrnSumm[k - 1, 11] = AdvisedQty.ToString("F2");
                    //GrdGrnSumm[k - 1, 12] = ReceivedQty.ToString("F2");
                    //GrdGrnSumm[k - 1, 13] = ShortageQty.ToString("F2");
                    //GrdGrnSumm[k - 1, 16] = ConversionQty.ToString("F2");
                    //GrdGrnSumm[k - 1, 17] = Value.ToString("F2");
                    GrdGrnSumm.AutoSizeCols();
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadRMSummary()
        {

            try
            {
                GrdGrnSumm.Cols.Count = 24;
                GrdGrnSumm.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectGRNSummary(TxtLocCode.Text, TxtGrnNo.Text, TxtSuppCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnRMGrnSummary", TxtSubgroupcode.Text,txtMaterial.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdGrnSumm.Rows.Count = 1;
                    GrdGrnSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGrnSumm.Tree.Style = TreeStyleFlags.None;
                    //GrdGrnSumm.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdGrnSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdGrnSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGrnSumm.AllowFreezing = AllowFreezingEnum.Both;
                    GrdGrnSumm.Cols.Frozen = 0;
                    GrdGrnSumm[0, 0] = "GRN No";
                    GrdGrnSumm[0, 1] = "GRN Date";
                    GrdGrnSumm[0, 2] = "DC No";
                    GrdGrnSumm[0, 3] = "DC Date";
                    GrdGrnSumm[0, 4] = "Bill No";
                    GrdGrnSumm[0, 5] = "Bill Date";
                    GrdGrnSumm[0, 6] = "Supplier Code";
                    GrdGrnSumm[0, 7] = "Supplier Name";
                    GrdGrnSumm[0, 8] = "Item Code";
                    GrdGrnSumm[0, 9] = "Item Name";
                    GrdGrnSumm[0, 10] = "Grade";
                    GrdGrnSumm[0, 11] = "Standard";
                    GrdGrnSumm[0, 12] = "Length";
                    GrdGrnSumm[0, 13] = "Width";
                    GrdGrnSumm[0, 14] = "Thickness";
                    GrdGrnSumm[0, 15] = "UOM";
                    GrdGrnSumm[0, 16] = "PurchaseUom";
                    GrdGrnSumm[0, 17] = "Density";
                    GrdGrnSumm[0, 18] = "GRN Qty";
                    GrdGrnSumm[0, 19] = "Standard Conversion Qty";
                    GrdGrnSumm[0, 20] = "Actual Conversion Qty";
                    GrdGrnSumm[0, 21] = "Rate";
                    GrdGrnSumm[0, 22] = "Value (Conversion Qty * Rate)";
                    GrdGrnSumm[0, 23] = "Purchase Bill No";


                    //*** Level One ***//
                    int j = 0;
                    Double GRNQty = 0.00, ConvQty = 0.00, value = 0.00,StdQty=0.00;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdGrnSumm.Rows.Add();
                        GrdGrnSumm[i, 0] = dt.Rows[j]["GrnNo"].ToString();
                        GrdGrnSumm[i, 1] = Convert.ToDateTime(dt.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");

                        GrdGrnSumm[i, 2] = dt.Rows[j]["DcNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["DcDate"].ToString()))
                        {
                            GrdGrnSumm[i, 3] =Convert.ToDateTime(dt.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 3] = "";
                        }
                        GrdGrnSumm[i, 4] = dt.Rows[j]["BillNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Rows[j]["BillDate"].ToString()))
                        {
                            GrdGrnSumm[i, 5] = Convert.ToDateTime(dt.Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGrnSumm[i, 5] = "";
                        }

                        GrdGrnSumm[i, 6] = dt.Rows[j]["SupplierCode"].ToString();
                        GrdGrnSumm[i, 7] = dt.Rows[j]["SupplierName"].ToString();
                        GrdGrnSumm[i, 8] = dt.Rows[j]["ItemCode"].ToString();
                        GrdGrnSumm[i, 9] = dt.Rows[j]["ItemName"].ToString();
                        GrdGrnSumm[i, 10] = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", dt.Rows[j]["Grade"].ToString());
                        GrdGrnSumm[i, 11] = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", dt.Rows[j]["Standard"].ToString());
                        GrdGrnSumm[i, 12] = dt.Rows[j]["Sp7"].ToString();
                        GrdGrnSumm[i, 13] = dt.Rows[j]["Sp4"].ToString();
                        GrdGrnSumm[i, 14] = dt.Rows[j]["Sp1"].ToString();
                        GrdGrnSumm[i, 15] = dt.Rows[j]["UOM"].ToString();
                        GrdGrnSumm[i, 16] = dt.Rows[j]["PurchaseUom"].ToString();
                        GrdGrnSumm[i, 17] = dt.Rows[j]["Density"].ToString();
                        GrdGrnSumm[i, 18] = dt.Rows[j]["GrnQty"].ToString();
                        if (Convert.ToDouble(dt.Rows[j]["ConversionWgt"].ToString()) != 0.00)
                        {
                            GrdGrnSumm[i, 19] = dt.Rows[j]["ConversionWgt"].ToString();
                        }
                        else
                        {
                            GrdGrnSumm[i, 19] = "";
                        }
                        GrdGrnSumm[i, 20] = dt.Rows[j]["ConversionQty"].ToString();
                        GrdGrnSumm[i, 21] = Convert.ToDouble(dt.Rows[j]["Rate"]).ToString("N2");
                        GrdGrnSumm[i, 22] = Convert.ToDouble(dt.Rows[j]["Value"]).ToString("N2");
                        String PBBillno = SW.SWGet_Name("VoucherNo", "Tbl_PurchaseBillGrnDt", "GrnNo", dt.Rows[j]["GrnNo"].ToString());
                        GrdGrnSumm[i, 23] = SW.SWGet_Name("BillNo", "Tbl_PurchaseBillHd", "VoucherNo", PBBillno);
                        StdQty = StdQty + Convert.ToDouble(dt.Rows[j]["ConversionWgt"].ToString());
                        GRNQty = GRNQty + Convert.ToDouble(dt.Rows[j]["GrnQty"].ToString());
                        ConvQty = ConvQty + Convert.ToDouble(dt.Rows[j]["ConversionQty"].ToString());
                        value = value + Convert.ToDouble(dt.Rows[j]["Value"].ToString());
                        j++;

                    }
                    GrdGrnSumm.Rows.Add();
                    GrdGrnSumm[GrdGrnSumm.Row - 1, 0] = "TOTAL";
                    GrdGrnSumm[GrdGrnSumm.Row - 1, 18] = GRNQty.ToString();
                    GrdGrnSumm[GrdGrnSumm.Row - 1, 19] = StdQty.ToString();
                    GrdGrnSumm[GrdGrnSumm.Row - 1, 20] = ConvQty.ToString();
                    GrdGrnSumm[GrdGrnSumm.Row - 1, 22] = value.ToString();
                    //GrdGrnSumm.Rows[0].AllowMerging = true;
                    GrdGrnSumm.Rows[GrdGrnSumm.Row - 1].StyleNew.BackColor = Color.LightCoral;
                    GrdGrnSumm.Rows[GrdGrnSumm.Row - 1].StyleNew.Font = new Font("ARIAL", 12, FontStyle.Bold);
                    //GrdGrnSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    GrdGrnSumm.AutoSizeCols();
                    //GrdGrnSumm.Subtotal(AggregateEnum.Clear);
                    //for (int c = 6; c < GrdGrnSumm.Cols.Count; c++)
                    //{
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 8);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 9);
                    //    GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 11);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 13);
                    //    //GrdGrnSumm.Subtotal(AggregateEnum.Sum, 0, 5, 14);
                    //    GrdGrnSumm.SubtotalPosition = SubtotalPositionEnum.AboveData;
                    //}


                    //FlexMatReqVsIssue.Refresh();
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
            Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
            if (Gateinward == "YES")
            {
                MdlAuto.Gateinward = 1;
            }
            else
            {
                MdlAuto.Gateinward = 0;
            }
            switch (_strOpt)
            {
                case "GRN":
                    if (CmbType.Text == "General" || CmbType.Text == "Detailed Report")
                    {
                        string str1 = "";
                        //string str1 = "SELECT DISTINCT A.GrnNo,A.GrnDate FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d  where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (MdlAuto.Gateinward == 1)
                        {
                            str1 = "SELECT DISTINCT A.GrnNo,A.GrnDate FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d,Tbl_POSupplierHd e  where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode  and a.SupplierCode=e.SupCode and c.maingroup=d.maingroupcode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        else
                        {
                            str1 = "SELECT DISTINCT A.GrnNo,A.GrnDate FROM Tbl_SupGrnHd A inner join Tbl_SupGrnDt B on A.GrnNo = B.GrnNo inner join tbl_itemhd c on b.ItemCode=c.ItemCode inner join tbl_itemsubgroup d on c.subgroup=d.Subgroupcode left join Tbl_POSupplierHd e  on a.SupplierCode=e.SupCode where   c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "e.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "GRN", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                        //string str1 = "Select Distinct a.GrnNo,a.GrnDate from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        string str1 = "Select Distinct a.GrnNo,a.GrnDate from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_PosupplierHd d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.SupplierCode=d.SupCode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                      
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "GRN", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    
                    break;

                case "Supplier":
                    if (CmbType.Text == "General" || CmbType.Text == "Detailed Report")
                    {
                        string str1 = "";
                        if (MdlAuto.Gateinward == 1)
                        {
                            //string str1 = "SELECT DISTINCT A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                            str1 = "SELECT DISTINCT A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d,Tbl_POSupplierHd e where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode  and a.SupplierCode=e.SupCode and c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        else
                        {
                            str1 = "SELECT DISTINCT A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A inner join Tbl_SupGrnDt B on  A.GrnNo = B.GrnNo  inner join tbl_itemhd c on b.ItemCode=c.ItemCode inner join tbl_itemsubgroup d on c.subgroup=d.Subgroupcode left join Tbl_POSupplierHd e on  a.SupplierCode=e.SupCode where c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "e.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "Supplier", "a.SupplierCode", "a.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                        //string str1 = "Select Distinct a.SupplierCode,a.SupplierName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        string str1 = "Select Distinct a.SupplierCode,a.SupplierName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_PosupplierHd d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.SupplierCode=d.SupCode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                      
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "Supplier", "a.SupplierCode", "a.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;

                case "Item":
                    if (CmbType.Text == "General" || CmbType.Text == "Detailed Report")
                    {
                        //string str1 = "SELECT DISTINCT B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        string str1 = "";
                        if (MdlAuto.Gateinward == 1)
                        {
                            str1 = "SELECT DISTINCT B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d,Tbl_POSupplierHd e where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode  and a.SupplierCode=e.SupCode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        else
                        {
                            str1 = "SELECT DISTINCT B.ItemCode,C.ItemName,C.CustomerPartNo FROM Tbl_SupGrnHd A inner join Tbl_SupGrnDt B on A.GrnNo = B.GrnNo inner join tbl_itemhd c on  b.ItemCode=c.ItemCode inner join tbl_itemsubgroup d on  c.subgroup=d.Subgroupcode  left join  Tbl_POSupplierHd e on a.SupplierCode=e.SupCode  where c.maingroup=d.maingroupcode  and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroup=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "e.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "Item", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                        //string str1 = "Select Distinct a.itemcode,a.Itemname,b.CustomerPartNo from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        string str1 = "Select Distinct a.itemcode,a.Itemname,b.CustomerPartNo from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_PosupplierHd d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.SupplierCode=d.SupCode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                       
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "Item", "a.itemcode", "a.Itemname", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                    }

                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;

                case "Location":
                    if (CmbType.Text == "General" || CmbType.Text == "Detailed Report")
                    {
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                        //string str1 = "Select Distinct a.LocationCode,d.LocationName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_Location d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.LocationCode=d.LocationCode and a.GrnDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                        string str1 = "Select Distinct a.LocationCode,d.LocationName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_Location d,Tbl_PosupplierHd e where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.LocationCode=d.LocationCode and a.SupplierCode=e.SupCode and a.GrnDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                       
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "e.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "Location", "a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;
                    
                case "SubgroupName":
                    if (CmbType.Text == "General" ||CmbType.Text == "Detailed Report")
                    {
                        string str1 = "";
                        //string str1 = "SELECT DISTINCT c.SubGroup,d.SubGroupName FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode   and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (MdlAuto.Gateinward == 1)
                        {
                            str1 = "SELECT DISTINCT c.SubGroup,d.SubGroupName FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d,Tbl_PosupplierHd e where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode  and a.SupplierCode=e.SupCode   and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        else
                        {
                            str1 = "SELECT DISTINCT c.SubGroup,d.SubGroupName FROM Tbl_SupGrnHd A inner join  Tbl_SupGrnDt B on A.GrnNo = B.GrnNo inner join tbl_itemhd c on  b.ItemCode=c.ItemCode inner join tbl_itemsubgroup d on  c.subgroup=d.Subgroupcode  left join Tbl_PosupplierHd e on a.SupplierCode=e.SupCode  where  c.maingroup=d.maingroupcode      and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                       
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "e.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "SubgroupName", "c.SubGroup", "d.SubGroupName", this, "where", "Category Code", "Category Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");  
                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                    //    string str1 = "Select Distinct c.SubGroupCode,c.SubGroupName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        string str1 = "Select Distinct c.SubGroupCode,c.SubGroupName from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_PosupplierHd d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.SupplierCode=d.SupCode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (txtMaterial.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.MaterialType=" + "'" + txtMaterial.Text + "'";
                        }
                        SW.SWComSearch(str1, "SubgroupName", "c.SubGroupCode", "c.SubGroupName", this, "where", "Category Code", "Category Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }

                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;



                case "Material":
                    if (CmbType.Text == "General" || CmbType.Text == "Detailed Report")
                    {
                        string str1 = "";
                        if (MdlAuto.Gateinward == 1)
                        {
                            str1 = "SELECT DISTINCT e.MaterialType FROM Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemhd c,tbl_itemsubgroup d,Tbl_PosupplierHd e where A.GrnNo = B.GrnNo and b.ItemCode=c.ItemCode and c.subgroup=d.Subgroupcode and c.maingroup=d.maingroupcode  and a.SupplierCode=e.SupCode   and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        else
                        {
                            str1 = "SELECT DISTINCT e.MaterialType FROM Tbl_SupGrnHd A inner join Tbl_SupGrnDt B on A.GrnNo = B.GrnNo inner join tbl_itemhd c on  b.ItemCode=c.ItemCode inner join tbl_itemsubgroup d on c.subgroup=d.Subgroupcode left join Tbl_PosupplierHd e on  a.SupplierCode=e.SupCode where  c.maingroup=d.maingroupcode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        }
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtItemCode.Text != "")



                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "d.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        SW.SWComSearch(str1, "Material", "e.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "RM Purchase")
                    {
                        string str1 = "Select Distinct d.MaterialType from ViwGrnRMSummary a, Tbl_ItemHd b,Tbl_ItemSubGroup c,Tbl_POSupplierHd d where a.ItemCode=b.ItemCode and c.SubGroupCode=b.SubGroup and a.SupplierCode=d.SupCode and a.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";

                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtGrnNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.GrnNo=" + "'" + TxtGrnNo.Text + "'";
                        }
                        if (TxtSuppCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtSuppCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtSubgroupcode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.SubGroupCode=" + "'" + TxtSubgroupcode.Text + "'";
                        }
                        SW.SWComSearch(str1, "Material", "d.MaterialType", "", this, "where", "Material Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }

                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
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

                case "GRN":
                    TxtGrnNo.Text = FrmView.listvar;
                    TxtSuppCode.Focus();
                    break;
                case "Supplier":
                    TxtSuppCode.Text = FrmView.listvar;
                    TxtSuppName.Text = FrmView.ListSubVar;
                    TxtItemCode.Focus();
                    break;
                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "SubgroupName":
                    TxtSubgroupcode.Text = FrmView.listvar;
                    TxtSubgroupName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;

                case "Material":
                    txtMaterial.Text = FrmView.listvar;
                    //GrdGrnSumm.Rows = 1;
                    break;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (CmbType.Text == "General")
            {
                LoadReport(TxtItemCode.Text);
            }
            else if (CmbType.Text == "RM Purchase")
            {
                LoadRMSummary();
            }
            else if (CmbType.Text == "Detailed Report")
            {
                LoadReportDetailed();
             }
            else
            {
                MessageBox.Show("Please Choose Report Type ");
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtGrnNo.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSuppCode.Clear();
            TxtSuppName.Clear();
            TxtSubgroupcode.Clear();
            TxtSubgroupName.Clear();
            txtMaterial.Clear();
            CmbType.SelectedIndex = -1;
           // GrdGrnSumm.Cols.Count = 7;
          //   GrdGrnSumm.Rows.Count = 0;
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
                if (CmbType.Text != "")
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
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
                if (CmbType.Text != "")
                {               
               
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                 
                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("GRN");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtGrnNo.Clear();
                        TxtMain.Clear();
                        TxtMainName.Clear();

                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtMainName.Clear();
                    TxtMain.Clear();
                    TxtGrnNo.Clear();
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp6.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtSuppName.Clear();
                        TxtSuppCode.Clear();
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if(CmbType.Text!="")
                {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSuppCode.Clear();
                TxtSuppName.Clear();
            }
             else
                {
                    MessageBox.Show("Select the Report Type");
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
                if (CmbType.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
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
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                    }

                }
                else
                {
                    MessageBox.Show("Select the Report Type");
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
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtItemName.Clear();
                    TxtItemCode.Clear();
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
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

        private void TxtSubgroupName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelpSub.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubgroupName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpSub.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubgroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubgroupName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtSubgroupcode.Clear();
                        TxtSubgroupName.Clear();
                    }

                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubgroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubgroupName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtSubgroupcode.Clear();
                    TxtSubgroupName.Clear();
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubgroupName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("SubgroupName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGroupName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtMainGroupName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtMainGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSubGName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSubGName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSubGName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrpOptions_Enter(object sender, EventArgs e)
        {

        }

        private void txtMaterial_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                Callsearch("Material");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMaterial_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GRNsummary");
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

        private void txtMaterial_Enter(object sender, EventArgs e)
        {
            lblhelpmaterial.Visible = true;
        }

        private void txtMaterial_Leave(object sender, EventArgs e)
        {
            lblhelpmaterial.Visible = false;
        }
   
    }
}
