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
    public partial class FrmGateInwardSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmGateInwardSummaryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmGateInwardSummaryRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmGateInwardSummaryRpt_Load(object sender, System.EventArgs e)
        {
            try
            {
                GrdGateInWardSumm.Rows.Count = 1;
                TxtAccountYear.Text = SW.AccountYear();
                LblCustomr.Visible = true;
                // CmbExport.Text = "Excel"; 
                LblBillNo.Visible = true;
                TxtBill.Visible = true;
                LblDCNo.Visible = false;
                TxtDC.Visible = false;
                LblType.Visible = true;
                CmbType1.Visible = true;
                LblPartyType.Visible = false;
                CmbPartyType.Visible = false;
                CmbType1.Text = "Bill";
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

        private void FrmGateInwardSummaryRpt_Activated(object sender, System.EventArgs e)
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

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSuppCode.Clear();
            TxtSuppName.Clear();
            TxtSupplierCode.Clear();
            LblType.Visible = true;
            CmbType1.Visible = true;
            LblPartyType.Visible = false;
            CmbPartyType.Visible = false;
            CmbPartyType.SelectedIndex = -1;
            CmbType.SelectedIndex = -1;
            LblBillNo.Visible = true;
            TxtBill.Visible = true;
            CmbType1.Text = "Bill";
            LblDCNo.Visible = false;
            TxtDC.Visible = false;
            TxtDC.Clear();
            TxtBill.Clear();
            //GrdGateInWardSumm.Rows.Count = 0;
            GrdGateInWardSumm.Rows.Count = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor"|| CmbType.Text == "Both")
                {
                    LoadReport(TxtItemCode.Text);
                }
                else if (CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
                {
                    LoadReport1(TxtItemCode.Text);
                }
                else
                {
                    MessageBox.Show("Please Choose Report Type ");
                }
            }
            else
            {
                MessageBox.Show("Please Choose Location Name");
            }
        }
        public void LoadReport1(string ItemCode)
        {
            try
            {
                GrdGateInWardSumm.Cols.Count = 12;
                GrdGateInWardSumm.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectGateInwardSummary(TxtLocCode.Text, CmbType.Text, TxtSupplierCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnGateInwardSummary", "",TxtBill.Text,TxtDC.Text,CmbPartyType.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdGateInWardSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGateInWardSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdGateInWardSumm.Tree.Column = 0;
                    GrdGateInWardSumm.Cols.Frozen = 4;
                    //set merging, dragging and freezing permissions
                    GrdGateInWardSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdGateInWardSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGateInWardSumm.AllowFreezing = AllowFreezingEnum.Both;

                    GrdGateInWardSumm[0, 0] = "Inward No";
                    GrdGateInWardSumm[0, 1] = "Inward Date";
                    GrdGateInWardSumm[0, 2] = "DC No";
                    GrdGateInWardSumm[0, 3] = "DC Date";
                    GrdGateInWardSumm[0, 4] = "Bill No";
                    GrdGateInWardSumm[0, 5] = "Bill Date";

                    GrdGateInWardSumm[0, 6] = "Vendor Code";
                    GrdGateInWardSumm[0, 7] = "Vendor Name";
                    GrdGateInWardSumm[0, 8] = "Item Code";
                    GrdGateInWardSumm[0, 9] = "Customer Part No";
                    GrdGateInWardSumm[0, 10] = "Item Name";
                    GrdGateInWardSumm[0, 11] = "Inward Qty";

                    //*** Level One ***//
                    int j = 0;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {

                        GrdGateInWardSumm.Rows.Add();
                        GrdGateInWardSumm[i, 0] = dt.Rows[j]["InwardNo"].ToString();
                        GrdGateInWardSumm[i, 1] = Convert.ToDateTime(dt.Rows[j]["InwardDate"]).ToString("dd/MM/yyyy");
                        GrdGateInWardSumm[i, 2] = dt.Rows[j]["DcNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["DcDate"].ToString()))
                        {
                            GrdGateInWardSumm[i, 3] = Convert.ToDateTime(dt.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 3] = "";
                        }
                        GrdGateInWardSumm[i, 4] = dt.Rows[j]["BillNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Rows[j]["BillDate"].ToString()))
                        {
                            GrdGateInWardSumm[i, 5] = Convert.ToDateTime(dt.Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 5] = "";
                        }
                     
                        GrdGateInWardSumm[i, 6] = dt.Rows[j]["VendorCode"].ToString();
                        GrdGateInWardSumm[i, 7] = dt.Rows[j]["VendorName"].ToString();
                        GrdGateInWardSumm[i, 8] = dt.Rows[j]["ItemCode"].ToString();
                        GrdGateInWardSumm[i, 9] = dt.Rows[j]["CustomerPartNo"].ToString();
                        GrdGateInWardSumm[i, 10] = dt.Rows[j]["ItemName"].ToString();
                        GrdGateInWardSumm[i, 11] = dt.Rows[j]["InwardQty"].ToString();
                        j++;
                    }


                    GrdGateInWardSumm.Rows[0].AllowMerging = true;
                    GrdGateInWardSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdGateInWardSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    GrdGateInWardSumm.AutoSizeCols();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport(string ItemCode)
        {
            try
            {
                GrdGateInWardSumm.Cols.Count = 14;
                GrdGateInWardSumm.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectGateInwardSummary(TxtLocCode.Text,CmbType.Text, TxtSupplierCode.Text, TxtItemCode.Text, TxtAccountYear.Text, TxtFrom.Text, TxtTo.Text, "BtnProcess", "",TxtBill.Text,TxtDC.Text,CmbPartyType.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdGateInWardSumm.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdGateInWardSumm.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdGateInWardSumm.Tree.Column = 0;
                    GrdGateInWardSumm.Cols.Frozen = 4;
                    //set merging, dragging and freezing permissions
                    GrdGateInWardSumm.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdGateInWardSumm.AllowDragging = AllowDraggingEnum.Both;
                    GrdGateInWardSumm.AllowFreezing = AllowFreezingEnum.Both;

                    GrdGateInWardSumm[0, 0] = "Inward No";
                    GrdGateInWardSumm[0, 1] = "Inward Date";
                    GrdGateInWardSumm[0, 2] = "DC No";
                    GrdGateInWardSumm[0, 3] = "DC Date";
                    GrdGateInWardSumm[0, 4] = "Bill No";
                    GrdGateInWardSumm[0, 5] = "Bill Date";
                    GrdGateInWardSumm[0, 6] = "Po No";
                    GrdGateInWardSumm[0, 7] = "Po Date";

                    GrdGateInWardSumm[0, 8] = "Vendor Code";
                    GrdGateInWardSumm[0, 9] = "Vendor Name";
                    GrdGateInWardSumm[0, 10] = "Item Code";
                    GrdGateInWardSumm[0, 11] = "Customer Part No";
                    GrdGateInWardSumm[0, 12] = "Item Name";
                    GrdGateInWardSumm[0, 13] = "Inward Qty";

                    //*** Level One ***//
                    int j = 0;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {

                        GrdGateInWardSumm.Rows.Add();
                        GrdGateInWardSumm[i, 0] = dt.Rows[j]["InwardNo"].ToString();
                        GrdGateInWardSumm[i, 1] = Convert.ToDateTime(dt.Rows[j]["InwardDate"]).ToString("dd/MM/yyyy");
                        GrdGateInWardSumm[i, 2] = dt.Rows[j]["DcNo"].ToString();
                        if (!String.IsNullOrEmpty(dt.Rows[j]["DcDate"].ToString()))
                        {
                            GrdGateInWardSumm[i, 3] = Convert.ToDateTime(dt.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 3] = "";
                        }
                        GrdGateInWardSumm[i, 4] = dt.Rows[j]["BillNo"].ToString();

                        if (!String.IsNullOrEmpty(dt.Rows[j]["BillDate"].ToString()))
                        {
                            GrdGateInWardSumm[i, 5] = Convert.ToDateTime(dt.Rows[j]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 5] = "";
                        }
                        GrdGateInWardSumm[i, 6] = dt.Rows[j]["PoNo"].ToString();
                        GrdGateInWardSumm[i, 7] =Convert.ToDateTime(dt.Rows[j]["PoDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdGateInWardSumm[i, 8] = dt.Rows[j]["VendorCode"].ToString();
                        GrdGateInWardSumm[i, 9] = dt.Rows[j]["VendorName"].ToString();
                        GrdGateInWardSumm[i, 10] = dt.Rows[j]["ItemCode"].ToString();
                        if (dt.Rows[j]["CustomerPartNo"].ToString() == "")
                        {
                            GrdGateInWardSumm[i, 11] = SW.SWGet_Name("CustomerPartNo", "Tbl_itemHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 11] = dt.Rows[j]["CustomerPartNo"].ToString();
                        }
                        if (dt.Rows[j]["ItemName"].ToString() == "")
                        {
                            GrdGateInWardSumm[i, 12] = SW.SWGet_Name("ItemName", "Tbl_itemHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        }
                        else
                        {
                            GrdGateInWardSumm[i, 12] = dt.Rows[j]["ItemName"].ToString();
                        }
                        GrdGateInWardSumm[i, 13] = dt.Rows[j]["InwardQty"].ToString();
                        j++;
                    }


                    GrdGateInWardSumm.Rows[0].AllowMerging = true;
                    GrdGateInWardSumm.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdGateInWardSumm.Tree.Sort(6, SortFlags.None, 0, 0);
                    GrdGateInWardSumm.AutoSizeCols();
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Supplier":
                    if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Both")
                    {
                        string str1 = " SELECT distinct a.VendorCode,a.VendorName FROM Tbl_GateInward a,Tbl_SupGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Supplier", "a.VendorCode", "a.VendorName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
                    {
                        string str1 = "SELECT distinct a.VendorCode,a.VendorName FROM Tbl_GateInward a,Tbl_CustGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Supplier", "a.VendorCode", "a.VendorName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }

                    break;
                    case "Item":
                    if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Both")
                    {
                        string str1 = " SELECT distinct b.Itemcode,c.ItemName,c.CustomerPartNo FROM Tbl_GateInward a,Tbl_SupGateInward b,Tbl_ItemHd c where a.InwardNo=b.InwardNo and c.ItemCode=b.Itemcode and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Item", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
                    {
                        string str1 = " SELECT distinct b.Itemcode,c.ItemName,c.CustomerPartNo FROM Tbl_GateInward a,Tbl_CustGateInward b,Tbl_ItemHd c where a.InwardNo=b.InwardNo and c.ItemCode=b.Itemcode and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtLocCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Item", "b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Desc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;

                case "Location":
                    if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return" || CmbType.Text == "Both")
                    {
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;
                case "Bill":
                    if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Both")
                    {
                        string str1 = " SELECT distinct a.BillNo,a.BillDate FROM Tbl_GateInward a,Tbl_SupGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Bill", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
                    {
                        string str1 = "SELECT distinct a.BillNo,a.BillDate FROM Tbl_GateInward a,Tbl_CustGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (TxtDC.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.DCNo=" + "'" + TxtDC.Text + "'";
                        }
                        SW.SWComSearch(str1, "Bill", "a.BillNo", "a.BillDate", this, "where", "Bill No", "Bill Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        MessageBox.Show("Select the Report Type");
                        return;
                    }
                    break;
                case "DC":
                    if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Both")
                    {
                        string str1 = " SELECT distinct a.DCNo,a.DCDate FROM Tbl_GateInward a,Tbl_SupGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        SW.SWComSearch(str1, "DC", "a.DCNo", "a.DCDate", this, "where", "DC No", "DC Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
                    {
                        string str1 = "SELECT distinct a.DCNo,a.DCDate FROM Tbl_GateInward a,Tbl_CustGateInward b where a.InwardNo=b.InwardNo and a.InwardDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) ";
                        if (TxtLocCode.Text != " ")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
                        }
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorType=" + "'" + CmbType.Text + "'";
                        }
                        if (TxtSupplierCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.VendorCode=" + "'" + TxtSupplierCode.Text + "'";
                        }
                        if (TxtBill.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.BillNo=" + "'" + TxtBill.Text + "'";
                        }
                        SW.SWComSearch(str1, "DC", "a.DCNo", "a.DCDate", this, "where", "DC No", "DC Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                case "Supplier":
                    TxtSupplierCode.Text = FrmView.listvar;
                    TxtSuppName.Text = FrmView.ListSubVar;
                    TxtItemCode.Focus();
                    break;
                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    BtnProcess.Focus();
                    break;
                case "Bill":
                    TxtBill.Text = FrmView.listvar;
                    break;
                case "DC":
                    TxtDC.Text = FrmView.listvar;
                    break;
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdGateInWardSumm.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdGateInWardSumm.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdGateInWardSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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
                LblHp2.Visible = true;       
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
                LblHp2.Visible = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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
                LblHp3.Visible = true;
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
                LblHp3.Visible = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtSuppName.Clear();
                        TxtSupplierCode.Clear();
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
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtSupplierCode.Clear();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Supplier" || CmbType.Text == "SubContractor" || CmbType.Text == "Customer" || CmbType.Text == "Returnable GRN" || CmbType.Text == "Sales Return")
            {
                TxtLocCode.Clear();
                TxtLocName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtSuppName.Clear();
                LblType.Visible = true;
                CmbType1.Visible = true;
                LblPartyType.Visible = false;
                CmbPartyType.Visible = false;
                //GrdGateInWardSumm.Rows.Count = 0;
                GrdGateInWardSumm.Rows.Count = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
            }
            else if (CmbType.Text == "Both")
            {
                TxtLocCode.Clear();
                TxtLocName.Clear();
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtSuppName.Clear();
                LblType.Visible = true;
                CmbType1.Visible = true;
                LblPartyType.Visible = true;
                CmbPartyType.Visible = true;
                //GrdGateInWardSumm.Rows.Count = 0;
                GrdGateInWardSumm.Rows.Count = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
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

        private void CmbType1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType1.Text == "Bill")
            {
                LblBillNo.Visible = true;
                TxtBill.Visible = true;
                LblDCNo.Visible = false;
                TxtDC.Visible = false;
                TxtDC.Clear();
            }
            else if (CmbType1.Text == "DC")
            {
                LblBillNo.Visible = false;
                TxtBill.Visible = false;
                LblDCNo.Visible = true;
                TxtDC.Visible = true;
                TxtBill.Clear();
            }
            else
            {
                LblBillNo.Visible = false;
                TxtBill.Visible = false;
                LblDCNo.Visible = false;
                TxtDC.Visible = false;
            }
        }

        private void TxtBill_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    Callsearch("Bill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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

        private void TxtBill_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHpBill.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBill_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Bill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtBill.Clear();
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

        private void TxtBill_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Bill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtBill.Clear();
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

        private void TxtBill_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHpBill.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDC_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("DC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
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

        private void TxtDC_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHpDC.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDC_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        TxtDC.Clear();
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

        private void TxtDC_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("DC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GateInwardSummaryRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    TxtDC.Clear();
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

        private void TxtDC_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHpDC.Visible = false;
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

        private void GrdGateInWardSumm_Click(object sender, EventArgs e)
        {

        }                                                 
    }
}
