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
    public partial class PurchaseBillTally : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();


        public PurchaseBillTally()
        {
            InitializeComponent();
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void TxtVendorCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void PurchaseBillTallySummary_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdInv);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            //CmbType.SelectedIndex = 0;
            //lblsaretno.Visible = false;
            //label3.Visible = true;
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        private void PurchaseBillTallySummary_KeyPress(object sender, KeyPressEventArgs e)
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

        private void PurchaseBillTallySummary_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    //Environment.Exit(0);
                    this.Hide();
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MaterialType":
                        string Sql4 = "select distinct b.category from PurchaseBillTally a,tbl_itemhd  b where a.MaterialCode=b.ItemCode and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccountYear ='" + MdlAuto.StrAccYear + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            Sql4 = Sql4 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtVoucherNo.Text != "")
                        {
                            Sql4 = Sql4 + "and" + " " + "a.VoucherNo=" + "'" + TxtVoucherNo.Text + "'";
                        }
                        if (TxtVendorCode.Text != "")
                        {
                            Sql4 = Sql4 + "and" + " " + "a.VendorCode=" + "'" + TxtVendorCode.Text + "'";
                        }
                        if (TxtBillNo.Text != "")
                        {
                            Sql4 = Sql4 + "and" + " " + "a.BillNo=" + "'" + TxtBillNo.Text + "'";
                        }
                        SW.SWComSearch(Sql4, "MaterialType", "b.category", "", this, "where", "Category", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    //SW.SWComSearch("select distinct  b.category  from PurchaseBillTally a,tbl_itemhd  b where a.MaterialCode=b.ItemCode and a.AccountYear ='" + MdlAuto.StrAccYear + "'", "MaterialType", "b.category", "", this, "where", "Category", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //break;

                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from PurchaseBillTally a,Tbl_Location  b where a.LocationCode=b.LocationCode ", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "VoucherNo1":
                        //string Sql = "select distinct a.VoucherNo,a.VoucherDate from PurchaseBillTally a,tbl_itemhd  b where a.MaterialCode=b.ItemCode and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                        string Sql = " select distinct a.VoucherNo,a.VoucherDate from PurchaseBillTally a left join tbl_itemhd  b on a.MaterialCode=b.ItemCode where  a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccountYear ='" + MdlAuto.StrAccYear + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            Sql = Sql + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtBillNo.Text != "")
                        {
                            Sql = Sql + "and" + " " + "a.BillNo=" + "'" + TxtBillNo.Text + "'";
                        }
                        if (TxtVendorCode.Text != "")
                        {
                            Sql = Sql + "and" + " " + "a.VendorCode=" + "'" + TxtVendorCode.Text + "'";
                        }
                        if (TxtMaterialType.Text != "")
                        {
                            Sql = Sql + "and" + " " + "b.category=" + "'" + TxtMaterialType.Text + "'";
                        }
                        SW.SWComSearch(Sql, "VoucherNo1", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "BillNo1":
                        string Sql1 = "select distinct a.BillNo,a.BillDate from PurchaseBillTally a left join tbl_itemhd  b on a.MaterialCode=b.ItemCode where a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccountYear ='" + MdlAuto.StrAccYear + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            Sql1 = Sql1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtVoucherNo.Text != "")
                        {
                            Sql1 = Sql1 + "and" + " " + "a.VoucherNo=" + "'" + TxtVoucherNo.Text + "'";
                        }
                        if (TxtVendorCode.Text != "")
                        {
                            Sql1 = Sql1 + "and" + " " + "a.VendorCode=" + "'" + TxtVendorCode.Text + "'";
                        }
                        if (TxtMaterialType.Text != "")
                        {
                            Sql1 = Sql1 + "and" + " " + "b.category=" + "'" + TxtMaterialType.Text + "'";
                        }
                        SW.SWComSearch(Sql1, "BillNo1", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "VendorCode1":
                        string Sql2 = "select distinct a.VendorCode as VendorCode from PurchaseBillTally a left join tbl_itemhd  b on a.MaterialCode=b.ItemCode where a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccountYear ='" + MdlAuto.StrAccYear + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            Sql2 = Sql2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtBillNo.Text != "")
                        {
                            Sql2 = Sql2 + "and" + " " + "a.BillNo=" + "'" + TxtBillNo.Text + "'";
                        }
                        if (TxtVoucherNo.Text != "")
                        {
                            Sql2 = Sql2 + "and" + " " + "a.VoucherNo=" + "'" + TxtVoucherNo.Text + "'";
                        }
                        if (TxtMaterialType.Text != "")
                        {
                            Sql2 = Sql2 + "and" + " " + "b.category=" + "'" + TxtMaterialType.Text + "'";
                        }
                        SW.SWComSearch(Sql2, "VendorCode1", "a.VendorCode", "", this, "where", "ERP Vendor Code", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                    case "MaterialType":
                        TxtMaterialType.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "VoucherNo1":
                        TxtVoucherNo.Text = FrmView.listvar;
                        TxtVoucherDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "BillNo1":
                        TxtBillNo.Text = FrmView.listvar;
                        TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "VendorCode1":
                        TxtVendorCode.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {
                if (MdlAuto.CompanyName == "SRI  ESWARI AUTO COMPONENTS (P) LTD")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        TallyLoadReport();
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                    }
                }
                else
                {
                    if (TxtLocationCode.Text != "")
                    {
                        TallyLoadReport1();
                    }
                    else
                    {
                        MessageBox.Show("Location Code should not be empty");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void TallyLoadReport1()
        {
            try
            {
                GrdInv.Cols = 26;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectPurchaseBillTally(TxtLocationCode.Text, TxtVoucherNo.Text, TxtBillNo.Text, TxtVendorCode.Text, TxtAccYear.Text, TxtFrom.Text, TxtTo.Text, "PurchaseBillTallySummaryOthers", TxtMaterialType.Text);
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Type";
                    GrdInv[0, 1] = "BillNo";
                    GrdInv[0, 2] = "Party Bill Date";
                    GrdInv[0, 3] = "VoucherDate";
                    GrdInv[0, 4] = "VendorCode";
                    GrdInv[0, 5] = "ERP VendorCode";
                    GrdInv[0, 6] = "PartyName";
                    GrdInv[0, 7] = "Amount";
                    GrdInv[0, 8] = "DiscountAmount";
                    GrdInv[0, 9] = "GST Percentage";
                    GrdInv[0, 10] = "CGSt Percentage";
                    GrdInv[0, 11] = "CGSt Amount";
                    GrdInv[0, 12] = "SGST percentage";
                    GrdInv[0, 13] = "SGST Amount";
                    GrdInv[0, 14] = "IGST Percentage";
                    GrdInv[0, 15] = "IGST Amount";
                    GrdInv[0, 16] = "GST Tax Total";
                    GrdInv[0, 17] = "TDS";
                    GrdInv[0, 18] = "OCAmt1";
                    GrdInv[0, 19] = "NetAmount";
                    GrdInv[0, 20] = "TDSPer";
                    GrdInv[0, 21] = "RndDiff";
                    GrdInv[0, 22] = "VoucherNo";
                    GrdInv[0, 23] = "Material Type";
                    GrdInv[0, 24] = "Supplier Category";
                    GrdInv[0, 25] = "Cost Category";


                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 150);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 120);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(22, 250);
                    GrdInv.set_ColWidth(21, 100);
                    GrdInv.set_ColWidth(23, 200);
                    GrdInv.set_ColWidth(24, 200);
                    // GrdInv.set_ColWidth(25, 200);
                    //GrdInv.set_ColWidth(22, 100);
                    //GrdInv.set_ColWidth(23, 100);
                    //GrdInv.set_ColWidth(24, 100);
                    //GrdInv.set_ColWidth(25, 100);
                    //GrdInv.set_ColWidth(26, 100);
                    //GrdInv.set_ColWidth(27, 100);
                    //GrdInv.set_ColWidth(28, 100);
                    //GrdInv.set_ColWidth(29, 100);
                    //GrdInv.set_ColWidth(30, 100);
                    //GrdInv.set_ColWidth(31, 250);
                    GrdInv.set_ColAlignment(3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftCenter);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["BillNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["BillDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["VoucherDate"]).ToString("dd-MM-yyyy");
                        string a = Convert.ToString(SW.SWGet_Name("VendorCode", "Tbl_VendorHd", "PartyCode", dtM.Rows[i]["VendorCode"].ToString()));
                        GrdInv[GrdInv.Rows - 1, 4] = a.ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["VendorCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartyName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDouble(dtM.Rows[i]["Amount"]);
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDouble(dtM.Rows[i]["DiscountAmount"]);
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDouble(dtM.Rows[i]["GstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtM.Rows[i]["CGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtM.Rows[i]["CGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtM.Rows[i]["SGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtM.Rows[i]["SGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtM.Rows[i]["IGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtM.Rows[i]["IGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtM.Rows[i]["GstTaxtotal"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtM.Rows[i]["TDS"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtM.Rows[i]["OCAmt1"]);
                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtM.Rows[i]["NetAmount"]);

                        //GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtM.Rows[i]["EdPer"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtM.Rows[i]["CessPer"]);
                        //GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtM.Rows[i]["CessPer1"]);
                        //GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtM.Rows[i]["SerTaxPer"]);
                        //GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TaxType"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtM.Rows[i]["TaxPer"]);
                        // GrdInv[GrdInv.Rows - 1, 21] = 0.00;
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtM.Rows[i]["TDSPer"]);
                        //GrdInv[GrdInv.Rows - 1, 24] = Convert.ToDouble(dtM.Rows[i]["EDSubTot"]);
                        //GrdInv[GrdInv.Rows - 1, 25] = Convert.ToDouble(dtM.Rows[i]["SerTaxSubTot"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtM.Rows[i]["RndDiff"]);
                        //GrdInv[GrdInv.Rows - 1, 27] = Convert.ToDouble(dtM.Rows[i]["SerCess"]);
                        //GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtM.Rows[i]["SerCess1"]);
                        //GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtM.Rows[i]["SerCessPer"]);
                        //GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtM.Rows[i]["SerCessPer1"]);
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["VoucherNo"].ToString();

                        //GrdInv[GrdInv.Rows - 1, 23] = Convert.ToString(SW.SWGet_Name("Category", "Tbl_Itemhd", "ItemCode", dtM.Rows[i]["MaterialCode"].ToString()));
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["purchasebilltype"].ToString();
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["CostCenter"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 25] = Convert.ToString(SW.SWGet_Name("CostCenter", "Tbl_Itemhd", "ItemCode", dtM.Rows[i]["MaterialCode"].ToString()));
                        //GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["VoucherNo"].ToString();
                        //double a = 0.00;
                        //double b = 0.00;
                        //double c = 0.00;
                        //a = Convert.ToDouble(dtM.Rows[i]["RoundAmount"].ToString()) - Convert.ToDouble(dtM.Rows[i]["Grossamount"].ToString());
                        //GrdInv[GrdInv.Rows - 1, 25] = Math.Round(a).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 25] = c;
                        j++;
                    }
                    //  GrdInv.AutoSizeCols();
                    //for (int c = 5; c <= 16; c++)
                    //{
                    //    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void TallyLoadReport()
        {
            try
            {
                GrdInv.Cols = 27;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectPurchaseBillTally(TxtLocationCode.Text, TxtVoucherNo.Text, TxtBillNo.Text, TxtVendorCode.Text, TxtAccYear.Text, TxtFrom.Text, TxtTo.Text, "PurchaseBillTallySummary", TxtMaterialType.Text);
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Type";
                    GrdInv[0, 1] = "BillNo";
                    GrdInv[0, 2] = "Party Bill Date";
                    GrdInv[0, 3] = "VoucherDate";
                    GrdInv[0, 4] = "GSTIN No";
                    GrdInv[0, 5] = "ERP VendorCode";
                    GrdInv[0, 6] = "PartyName";
                    GrdInv[0, 7] = "Amount";
                    GrdInv[0, 8] = "DiscountAmount";
                    GrdInv[0, 9] = "GST Percentage";
                    GrdInv[0, 10] = "CGSt Percentage";
                    GrdInv[0, 11] = "CGSt Amount";
                    GrdInv[0, 12] = "SGST percentage";
                    GrdInv[0, 13] = "SGST Amount";
                    GrdInv[0, 14] = "IGST Percentage";
                    GrdInv[0, 15] = "IGST Amount";
                    GrdInv[0, 16] = "GST Tax Total";
                    GrdInv[0, 17] = "TDS";
                    GrdInv[0, 18] = "OCAmt1";
                    GrdInv[0, 19] = "TCS Per";
                    GrdInv[0, 20] = "TCS Amount";
                    GrdInv[0, 21] = "NetAmount";
                    GrdInv[0, 22] = "TDSPer";
                    GrdInv[0, 23] = "RndDiff";
                    GrdInv[0, 24] = "VoucherNo";
                    //  GrdInv[0, 23] = "Material Type";
                    GrdInv[0, 25] = "Supplier Category";
                    GrdInv[0, 26] = "Cost Category";


                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 150);
                    GrdInv.set_ColWidth(4, 150);
                    GrdInv.set_ColWidth(5, 150);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 150);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 120);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(22, 250);
                    GrdInv.set_ColWidth(21, 100);
                    GrdInv.set_ColWidth(23, 200);
                    GrdInv.set_ColWidth(24, 200);
                    GrdInv.set_ColWidth(25, 200);
                    GrdInv.set_ColWidth(26, 200);
                    // GrdInv.set_ColWidth(25, 200);
                    //GrdInv.set_ColWidth(22, 100);
                    //GrdInv.set_ColWidth(23, 100);
                    //GrdInv.set_ColWidth(24, 100);
                    //GrdInv.set_ColWidth(25, 100);
                    //GrdInv.set_ColWidth(26, 100);
                    //GrdInv.set_ColWidth(27, 100);
                    //GrdInv.set_ColWidth(28, 100);
                    //GrdInv.set_ColWidth(29, 100);
                    //GrdInv.set_ColWidth(30, 100);
                    //GrdInv.set_ColWidth(31, 250);
                    GrdInv.set_ColAlignment(3, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignLeftCenter);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["BillNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dtM.Rows[i]["BillDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["VoucherDate"]).ToString("dd-MM-yyyy");
                        //string a = Convert.ToString(SW.SWGet_Name("VendorCode", "Tbl_VendorHd", "PartyCode", dtM.Rows[i]["VendorCode"].ToString()));
                        //GrdInv[GrdInv.Rows - 1, 4] = a.ToString();
                        string a = Convert.ToString(SW.SWGet_Name("GstInNo", "Tbl_VendorHd", "PartyCode", dtM.Rows[i]["VendorCode"].ToString()));
                        GrdInv[GrdInv.Rows - 1, 4] = a.ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["VendorCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PartyName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDouble(dtM.Rows[i]["Amount"]);
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDouble(dtM.Rows[i]["DiscountAmount"]);
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDouble(dtM.Rows[i]["GstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 10] = Convert.ToDouble(dtM.Rows[i]["CGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 11] = Convert.ToDouble(dtM.Rows[i]["CGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 12] = Convert.ToDouble(dtM.Rows[i]["SGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 13] = Convert.ToDouble(dtM.Rows[i]["SGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 14] = Convert.ToDouble(dtM.Rows[i]["IGstPercentage"]);
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDouble(dtM.Rows[i]["IGstAmount"]);
                        GrdInv[GrdInv.Rows - 1, 16] = Convert.ToDouble(dtM.Rows[i]["GstTaxtotal"]);
                        GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtM.Rows[i]["TDS"]);
                        GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtM.Rows[i]["OCAmt1"]);

                        GrdInv[GrdInv.Rows - 1, 19] = Convert.ToString(dtM.Rows[i]["TCSPer"]);
                        GrdInv[GrdInv.Rows - 1, 20] = Convert.ToString(dtM.Rows[i]["TCSAmount"]);
                        GrdInv[GrdInv.Rows - 1, 21] = Convert.ToDouble(dtM.Rows[i]["NetAmount"]);

                        //GrdInv[GrdInv.Rows - 1, 17] = Convert.ToDouble(dtM.Rows[i]["EdPer"]);
                        //GrdInv[GrdInv.Rows - 1, 18] = Convert.ToDouble(dtM.Rows[i]["CessPer"]);
                        //GrdInv[GrdInv.Rows - 1, 19] = Convert.ToDouble(dtM.Rows[i]["CessPer1"]);
                        //GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtM.Rows[i]["SerTaxPer"]);
                        //GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["TaxType"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtM.Rows[i]["TaxPer"]);
                        // GrdInv[GrdInv.Rows - 1, 21] = 0.00;
                        GrdInv[GrdInv.Rows - 1, 22] = Convert.ToDouble(dtM.Rows[i]["TDSPer"]);
                        //GrdInv[GrdInv.Rows - 1, 24] = Convert.ToDouble(dtM.Rows[i]["EDSubTot"]);
                        //GrdInv[GrdInv.Rows - 1, 25] = Convert.ToDouble(dtM.Rows[i]["SerTaxSubTot"]);
                        GrdInv[GrdInv.Rows - 1, 23] = Convert.ToDouble(dtM.Rows[i]["RndDiff"]);
                        //GrdInv[GrdInv.Rows - 1, 27] = Convert.ToDouble(dtM.Rows[i]["SerCess"]);
                        //GrdInv[GrdInv.Rows - 1, 28] = Convert.ToDouble(dtM.Rows[i]["SerCess1"]);
                        //GrdInv[GrdInv.Rows - 1, 29] = Convert.ToDouble(dtM.Rows[i]["SerCessPer"]);
                        //GrdInv[GrdInv.Rows - 1, 20] = Convert.ToDouble(dtM.Rows[i]["SerCessPer1"]);
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["VoucherNo"].ToString();

                        //GrdInv[GrdInv.Rows - 1, 23] = Convert.ToString(SW.SWGet_Name("Category", "Tbl_Itemhd", "ItemCode", dtM.Rows[i]["MaterialCode"].ToString()));
                        //  GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["category"].ToString();
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["purchasebilltype"].ToString();
                        GrdInv[GrdInv.Rows - 1, 26] = dtM.Rows[i]["CostCenter"].ToString();
                        //GrdInv[GrdInv.Rows - 1, 25] = Convert.ToString(SW.SWGet_Name("CostCenter", "Tbl_Itemhd", "ItemCode", dtM.Rows[i]["MaterialCode"].ToString()));
                        //GrdInv[GrdInv.Rows - 1, 27] = dtM.Rows[i]["VoucherNo"].ToString();
                        //double a = 0.00;
                        //double b = 0.00;
                        //double c = 0.00;
                        //a = Convert.ToDouble(dtM.Rows[i]["RoundAmount"].ToString()) - Convert.ToDouble(dtM.Rows[i]["Grossamount"].ToString());
                        //GrdInv[GrdInv.Rows - 1, 25] = Math.Round(a).ToString("F2");
                        //GrdInv[GrdInv.Rows - 1, 25] = c;
                        j++;
                    }
                    //  GrdInv.AutoSizeCols();
                    //for (int c = 5; c <= 16; c++)
                    //{
                    //    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtVendorCode.Clear();
            TxtVoucherNo.Clear();
            TxtBillNo.Clear();
            TxtBillNo.Clear();
            TxtVoucherDate.Clear();
            TxtBillDate.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtMaterialType.Clear();
            GrdInv.Rows = 1;

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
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
            GrdInv.PrintGrid("Invoice",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                FrmV.Show(this);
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
                    //if (CmbTally.Checked == false)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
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
                //if (CmbTally.Checked == false)
                {
                    //if (CmbInvType.Text == "")
                    //{
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("VoucherNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("VoucherNo1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("VoucherNo1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillNo_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("BillNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("BillNo1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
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

        private void TxtBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("BillNo1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("VendorCode1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("VendorCode1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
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

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("VendorCode1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_TextChanged(object sender, EventArgs e)
        {

        }





        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/03/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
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
                Bl.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            TxtFrom.Focus();
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            TxtTo.Focus();
        }

        private void TxtMaterialType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MaterialType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMaterialType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    //if (CmbTally.Checked == false)
                    {
                        Callsearch("MaterialType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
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

        private void TxtMaterialType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("MaterialType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillTally");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
