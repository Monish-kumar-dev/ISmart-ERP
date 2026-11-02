using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPurchaseRevRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable Dt=new DataTable();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;

        public FrmPurchaseRevRpt()
        {
            InitializeComponent();
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRevRpt");
                FrmV.ShowDialog(this);
            }
            else
                MessageBox.Show("Please Select the type");
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRevRpt");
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
                MessageBox.Show("Please Select the type");
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRevRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
                MessageBox.Show("Please Select the type");
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Supplier":
                        if (Cmbtype.Text == "SUPPLIER PO" || Cmbtype.Text == "SUBCONTRACTOR PO")
                        {
                            TxtItemCode.Text = FrmView.listvar;
                        }
                        else
                        {
                            TxtItemCode.Text = FrmView.listvar;
                            TxtItemName.Text = FrmView.ListSubVar;
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Supplier":
                        if (Cmbtype.Text == "SUPPLIER PRICE PANEL")
                            SW.SWComSearch("select distinct a.SupplierCode,b.PartyName from Tbl_SupMat a,Tbl_VendorHd b where a.SupplierCode=b.PartyCode", "Supplier", "a.SupplierCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "SUBCONTRACTOR PRICE PANEL")
                            SW.SWComSearch("select distinct SubContractCode,SubContractName from Tbl_SubOpMap", "Supplier", "SubContractCode", "SubContractName", this, "", "SubContract Code", "SubContract Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "ITEM")
                            SW.SWComSearch("SELECT distinct ItemCode,ItemName,Customerpartno FROM tbl_itemhd", "Supplier", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Desc", "Customerpartno", "Customer Partno", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "SUPPLIER PO")
                            SW.SWComSearch("SELECT distinct a.PoNo,a.PoDate,b.PartyName  from tbl_posupplierhd a,Tbl_VendorHd b where a.SupCode=b.PartyCode and a.PoNo in(select PoNo from Tbl_POSupplierAmdHd)", "Supplier", "a.PoNo", "a.PoDate", this, "where", "PO No", "PO Date", "Desc", "b.PartyName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "SUBCONTRACTOR PO")
                            SW.SWComSearch("SELECT distinct a.PONo,a.PODt,a.SCName from Tbl_SCPOHd a where a.PONo in(select PONO as PONo from Tbl_SubConPoAmdHd)", "Supplier", "a.PONo", "a.PODt", this, "where", "PO No", "PO Date", "Desc", "a.SCName", "SubContractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            if (Cmbtype.Text == "SUPPLIER PRICE PANEL" || Cmbtype.Text == "SUBCONTRACTOR PRICE PANEL")
            {
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Party Should not be empty");
                    return;
                }
            }
            else if (Cmbtype.Text == "ITEM")
            {
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Should not be empty");
                    return;
                }
            }
            else if (Cmbtype.Text == "SUPPLIER PO")
            {
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("PO No Should not be empty");
                    return;
                }
            }
            else if (Cmbtype.Text == "SUBCONTRACTOR PO")
            {
                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("PO No Should not be empty");
                    return;
                }
            }
            string date = "";
            string date1 = "";
            //if (TxtItemCode.Text != "")
            //{
            this.GrdAnne1.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            DataTable Dt = new DataTable();
            DataTable Dt1 = new DataTable();
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdAnne1.Styles.Add("ColumnColor");
            cc.BackColor = Color.LightBlue;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdAnne1.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdAnne1.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.LightGoldenrodYellow;
            C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdAnne1.Styles.Add("ColumnColor3");
            cc3.BackColor = Color.LightGreen;
            C1.Win.C1FlexGrid.CellStyle fixedColor = this.GrdAnne1.Styles.Add("ColumnColor3");
            fixedColor.BackColor = Color.Purple;
            C1.Win.C1FlexGrid.CellStyle fixedForeColor = this.GrdAnne1.Styles.Add("ColumnColor3");
            fixedForeColor.ForeColor = Color.White;

            if (Cmbtype.Text == "SUPPLIER PRICE PANEL")
            {
                Dt = BL.PurchaseRevision(TxtItemCode.Text, "Supplier");
                Dt1 = BL.PurchaseRevision(TxtItemCode.Text, "SupplierCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Rows.Fixed = 3;
                GrdAnne1.Cols.Count = 13;

                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1.Cols[0].Width = 100;
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1.Cols[1].Width = 100;
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1.Cols[2].Width = 250;
                    GrdAnne1[2, 3] = "SubGroup Name";
                    GrdAnne1.Cols[3].Width = 200;
                    GrdAnne1[2, 4] = "Item Code";
                    GrdAnne1.Cols[4].Width = 100;
                    GrdAnne1[2, 5] = "Item Name";
                    GrdAnne1.Cols[5].Width = 200;
                    GrdAnne1[2, 6] = "Rate";
                    GrdAnne1.Cols[6].Width = 80;
                    GrdAnne1[2, 7] = "UOM";
                    GrdAnne1.Cols[7].Width = 90;
                    GrdAnne1[2, 8] = "Valid Till";
                    GrdAnne1.Cols[8].Width = 90;
                    //GrdAnne1[2, 9] = "ED(%)";
                    //GrdAnne1.Cols[9].Width = 80;
                    //GrdAnne1[2, 10] = "Vat(%)";
                    //GrdAnne1.Cols[10].Width = 80;
                    //GrdAnne1[2, 11] = "CST(%)";
                    //GrdAnne1.Cols[11].Width = 80;
                    GrdAnne1[2, 9] = "Revised By";
                    GrdAnne1.Cols[9].Width = 100;
                    GrdAnne1[2, 10] = "Revised Date";
                    GrdAnne1.Cols[10].Width = 100;
                    GrdAnne1[2, 11] = "Approved By";
                    GrdAnne1.Cols[11].Width = 100;
                    GrdAnne1[2, 12] = "Approved Date";
                    GrdAnne1.Cols[12].Width = 100;

                    int RevNo = 0;

                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;
                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevNo"])) && (row.Field<string>("ItemCode") == Convert.ToString(Dt.Rows[i]["ItemCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }
                        if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                       
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["RevReason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["SubGroupName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["ItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["ItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["Rate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["ValidTill"];
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["ED"];
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["VAT"];
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["CST"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());                       
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = date1;                       
                        String SSv = SW.SWGet_NameTwo("UserId", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        String SSv2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SSv);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SSv2);
                        string entrydate = SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        if (entrydate == "" || entrydate == null)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy");
                        }
                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "Supplier Revision History";
                        GrdAnne1[1, i] = "Supplier : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                        GrdAnne1.Rows[1].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedColor;
                        GrdAnne1.Rows[1].Style = fixedForeColor;
                        GrdAnne1.Rows[0].Style = fixedForeColor; 
                        
                    }
                }
                GrdAnne1.Rows[2].Style = fixedColor;
                GrdAnne1.Rows[2].Style = fixedForeColor; 
                GrdAnne1.Cols[3].AllowMerging = false;
                GrdAnne1.Cols[0].AllowMerging = true;
                GrdAnne1.Cols[1].AllowMerging = true;
                GrdAnne1.Cols[2].AllowMerging = true;
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
              

               
            }
            else if (Cmbtype.Text == "ITEM")
            {
                Dt = BL.PurchaseRevision(TxtItemCode.Text, "Item");
                if (Dt.Rows.Count > 0)
                {
                    Dt1 = BL.PurchaseRevision(Dt.Rows[0]["ItemCode"].ToString(), "ItemCHANGE");
                }
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Cols.Count = 46;


                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;


                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1.Cols[0].Width = 80;
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1.Cols[1].Width = 80;
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1.Cols[2].Width = 200;
                    GrdAnne1[2, 3] = "MainGroup Name";
                    GrdAnne1.Cols[3].Width = 250;
                    GrdAnne1[2, 4] = "SubGroup Name";
                    GrdAnne1.Cols[4].Width = 250;
                    GrdAnne1[2, 5] = "Item Code";
                    GrdAnne1.Cols[5].Width = 100;
                    GrdAnne1[2, 6] = "Item Name";
                    GrdAnne1.Cols[6].Width = 250;
                    GrdAnne1[2, 7] = "UOM";
                    GrdAnne1.Cols[7].Width = 100;
                    GrdAnne1[2, 8] = "Cost";
                    GrdAnne1.Cols[8].Width = 100;
                    GrdAnne1[2, 9] = "Minimum Stock Qty";
                    GrdAnne1.Cols[9].Width = 120;
                    GrdAnne1[2, 10] = "Maximum Stock Qty";
                    GrdAnne1.Cols[10].Width = 120;
                    GrdAnne1[2, 11] = "Reorder Level Qty";
                    GrdAnne1.Cols[11].Width = 120;
                    GrdAnne1[2, 12] = "Minimum Order Qty";
                    GrdAnne1.Cols[12].Width = 120;
                    GrdAnne1[2, 13] = "Serial No Applicable";
                    GrdAnne1.Cols[13].Width = 150;
                    GrdAnne1[2, 14] = "Brand Name";
                    GrdAnne1.Cols[14].Width = 150;
                    GrdAnne1[2, 15] = "Model";
                    GrdAnne1.Cols[15].Width = 150;
                    GrdAnne1[2, 16] = "Product Series";
                    GrdAnne1.Cols[16].Width = 150;
                    GrdAnne1[2, 17] = "Conversion Type";
                    GrdAnne1.Cols[17].Width = 150;
                    GrdAnne1[2, 18] = "Born Applicable";
                    GrdAnne1.Cols[18].Width = 80;
                    GrdAnne1[2, 19] = "Import Items";
                    GrdAnne1.Cols[19].Width = 80;
                    GrdAnne1[2, 20] = "Mould Items";
                    GrdAnne1.Cols[20].Width = 80;
                    GrdAnne1[2, 21] = "Drawing No";
                    GrdAnne1.Cols[21].Width = 80;
                    GrdAnne1[2, 22] = "Item Type";
                    GrdAnne1.Cols[22].Width = 80;
                    GrdAnne1[2, 23] = "Conversion UOM";
                    GrdAnne1.Cols[23].Width = 100;
                    GrdAnne1[2, 24] = "Inspection Required";
                    GrdAnne1.Cols[24].Width = 100;
                    GrdAnne1[2, 25] = "Minimum";
                    GrdAnne1.Cols[25].Width = 80;
                    GrdAnne1[2, 26] = "Maximum";
                    GrdAnne1.Cols[26].Width = 80;
                    GrdAnne1[2, 27] = "Watts";
                    GrdAnne1.Cols[27].Width = 80;
                    GrdAnne1[2, 28] = "Voltage";
                    GrdAnne1.Cols[28].Width = 80;
                    GrdAnne1[2, 29] = "Class";
                    GrdAnne1.Cols[29].Width = 100;
                    GrdAnne1[2, 30] = "Classification";
                    GrdAnne1.Cols[30].Width = 100;
                    GrdAnne1[2, 31] = "Height";
                    GrdAnne1.Cols[31].Width = 100;
                    GrdAnne1[2, 32] = "Weight";
                    GrdAnne1.Cols[32].Width = 100;
                    GrdAnne1[2, 33] = "Thickness";
                    GrdAnne1.Cols[33].Width = 100;
                    GrdAnne1[2, 34] = "Colour";
                    GrdAnne1.Cols[34].Width = 100;
                    GrdAnne1[2, 35] = "Minuom";
                    GrdAnne1.Cols[35].Width = 100;
                    GrdAnne1[2, 36] = "MaxUom";
                    GrdAnne1.Cols[36].Width = 100;
                    GrdAnne1[2, 37] = "Issue";
                    GrdAnne1.Cols[37].Width = 100;
                    GrdAnne1[2, 38] = "In Activate";
                    GrdAnne1.Cols[38].Width = 100;
                    GrdAnne1[2, 39] = "De Active";
                    GrdAnne1.Cols[39].Width = 100;
                    GrdAnne1[2, 40] = "Alpha1";
                    GrdAnne1.Cols[40].Width = 100;
                    GrdAnne1[2, 41] = "Alpha2";
                    GrdAnne1.Cols[41].Width = 100;

                    GrdAnne1[2, 42] = "Revised By";
                    GrdAnne1.Cols[42].Width = 150;
                    GrdAnne1[2, 43] = "Revised Date";
                    GrdAnne1.Cols[43].Width = 100;
                    GrdAnne1[2, 44] = "Approved By";
                    GrdAnne1.Cols[44].Width = 150;
                    GrdAnne1[2, 45] = "Approved Date";
                    GrdAnne1.Cols[45].Width = 100;
                
                    int RevNo = 0;

                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        

                      CellStyle  NewStyle = GrdAnne1.Styles.Add("NewStyle");
                      NewStyle.BackColor = System.Drawing.Color.Orange;


                      if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                      {
                          date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                      }
                      if (Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                      {
                          date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                      }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["Reason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["MainGroupName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["SubGroupName"];

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["ItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["ItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["Cost"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["MinStockQty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["MaxStockQty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["ReLevelQty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Dt.Rows[i]["MinOrderQty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt.Rows[i]["SerialNoApplicable"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Dt.Rows[i]["BrandName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt.Rows[i]["Model"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = Dt.Rows[i]["ProductSeries"];

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt.Rows[i]["SubGroupName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 18] = Dt.Rows[i]["BomApplicable"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = Dt.Rows[i]["ImportItems"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 20] = Dt.Rows[i]["MouldItems"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Dt.Rows[i]["DrawingNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 22] = Dt.Rows[i]["ItemType"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 23] = Dt.Rows[i]["ConvUom"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 24] = Dt.Rows[i]["Inspection"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 25] = Dt.Rows[i]["MinimumIssue"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 26] = Dt.Rows[i]["MaximumIssue"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 27] = Dt.Rows[i]["Watts"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 28] = Dt.Rows[i]["Voltage"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 29] = Dt.Rows[i]["Class"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 30] = Dt.Rows[i]["Classification"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 31] = Dt.Rows[i]["Height"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 32] = Dt.Rows[i]["Weights"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 33] = Dt.Rows[i]["Thickness"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 34] = Dt.Rows[i]["Colour"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 35] = Dt.Rows[i]["Minuom"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 36] = Dt.Rows[i]["MaxUom"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 37] = Dt.Rows[i]["ChkIsssue"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 38] = Dt.Rows[i]["ChkDeActive"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 39] = Dt.Rows[i]["Inactivate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 40] = Dt.Rows[i]["Alpha1"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 41] = Dt.Rows[i]["Alpha2"];

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 42] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 43] = date1;
                        String SSv = SW.SWGet_Name("UserId", "Tbl_ItemApproval", "ItemCode", TxtItemCode.Text);
                        String SSv2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SSv);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 44] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SSv2);

                        string entrydate = SW.SWGet_Name("EntryDate", "Tbl_ItemApproval", "ItemCode", TxtItemCode.Text);
                        if (entrydate == "" || entrydate == null)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 45] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 45] = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_ItemApproval", "ItemCode", TxtItemCode.Text)).ToString("dd/MM/yyyy");
                        }

                        
                        if(Dt.Rows[i]["UOM"].ToString()!=Dt1.Rows[i]["UOM"].ToString())
                        {
                        GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 7, NewStyle);
                        
                        }
                        
                        if (Dt.Rows[i]["Cost"].ToString() != Dt1.Rows[i]["Cost"].ToString())
                        {
                           
                          GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 8, NewStyle);
                        }
                        if (Dt.Rows[i]["MinStockQty"].ToString() != Dt1.Rows[i]["MinStockQty"].ToString())
                        {
                           
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 9, NewStyle);
                        }
                        if (Dt.Rows[i]["MaxStockQty"].ToString() != Dt1.Rows[i]["MaxStockQty"].ToString())
                        {
                          
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 10, NewStyle);
                        }
                        if (Dt.Rows[i]["ReLevelQty"].ToString() != Dt1.Rows[i]["ReLevelQty"].ToString())
                        {
                           
                             GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 11, NewStyle);
                        }
                        if (Dt.Rows[i]["MinOrderQty"].ToString() != Dt1.Rows[i]["MinOrderQty"].ToString())
                        {
                           
                             GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 12, NewStyle);
                        }
                        if (Dt.Rows[i]["SerialNoApplicable"].ToString() != Dt1.Rows[i]["SerialNoApplicable"].ToString())
                        {
                           
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 13, NewStyle);
                        }
                        if (Dt.Rows[i]["BrandName"].ToString() != Dt1.Rows[i]["BrandName"].ToString())
                        {
                            
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 14, NewStyle);
                        }
                        if (Dt.Rows[i]["Model"].ToString() != Dt1.Rows[i]["Model"].ToString())
                        {
                          
                             GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 15, NewStyle);

                        }
                        if (Dt.Rows[i]["ProductSeries"].ToString() != Dt1.Rows[i]["ProductSeries"].ToString())
                        {
                           
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 16, NewStyle);
                        }
                        if (Dt.Rows[i]["SubGroupName"].ToString() != Dt1.Rows[i]["SubGroupName"].ToString())
                        {
                         
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 17, NewStyle);
                        }
                        if (Dt.Rows[i]["BomApplicable"].ToString() != Dt1.Rows[i]["BomApplicable"].ToString())
                        {
                          
                          GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 18, NewStyle);
                        }
                        if (Dt.Rows[i]["ImportItems"].ToString() != Dt1.Rows[i]["ImportItems"].ToString())
                        {
                          GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 19, NewStyle);
                        }
                        if (Dt.Rows[i]["MouldItems"].ToString() != Dt1.Rows[i]["MouldItems"].ToString())
                        {
                           
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 20, NewStyle);
                        }
                        if (Dt.Rows[i]["DrawingNo"].ToString() != Dt1.Rows[i]["DrawingNo"].ToString())
                        {
                           
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 21, NewStyle);
                        }
                        if (Dt.Rows[i]["ItemType"].ToString() != Dt1.Rows[i]["ItemType"].ToString())
                        {
                            
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 22, NewStyle);
                        }
                        if (Dt.Rows[i]["ConvUom"].ToString() != Dt1.Rows[i]["ConvUom"].ToString())
                        {
                          GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 23, NewStyle);
                        }
                        if (Dt.Rows[i]["Inspection"].ToString() != Dt1.Rows[i]["Inspection"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 24, NewStyle);
                        }
                        if (Dt.Rows[i]["MinimumIssue"].ToString() != Dt1.Rows[i]["MinimumIssue"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 25, NewStyle);
                        }
                        if (Dt.Rows[i]["MaximumIssue"].ToString() != Dt1.Rows[i]["MaximumIssue"].ToString())
                        {
                             GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 26, NewStyle);
                        }
                        if (Dt.Rows[i]["Watts"].ToString() != Dt1.Rows[i]["Watts"].ToString())
                        {
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 27, NewStyle);
                        }
                        if (Dt.Rows[i]["Voltage"].ToString() != Dt1.Rows[i]["Voltage"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 28, NewStyle);
                        }
                        if (Dt.Rows[i]["Class"].ToString() != Dt1.Rows[i]["Class"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 29, NewStyle);
                        }
                        if (Dt.Rows[i]["Classification"].ToString() != Dt1.Rows[i]["Classification"].ToString())
                        {
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 30, NewStyle);
                        }
                        if (Dt.Rows[i]["Height"].ToString() != Dt1.Rows[i]["Height"].ToString())
                        {
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 31, NewStyle);
                        }
                        if (Dt.Rows[i]["Weights"].ToString() != Dt1.Rows[i]["Weights"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 32, NewStyle);
                        }
                        if (Dt.Rows[i]["Thickness"].ToString() != Dt1.Rows[i]["Thickness"].ToString())
                        {
                           GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 33, NewStyle);
                        }
                        if (Dt.Rows[i]["Colour"].ToString() != Dt1.Rows[i]["Colour"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 34, NewStyle);
                        }
                        if (Dt.Rows[i]["Minuom"].ToString() != Dt1.Rows[i]["Minuom"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 35, NewStyle);
                        }
                        if (Dt.Rows[i]["MaxUom"].ToString() != Dt1.Rows[i]["MaxUom"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 36, NewStyle);
                        }
                        if (Dt.Rows[i]["ChkIsssue"].ToString() != Dt1.Rows[i]["ChkIsssue"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 37, NewStyle);
                        }
                        if (Dt.Rows[i]["ChkDeActive"].ToString() != Dt1.Rows[i]["ChkDeActive"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 38, NewStyle);
                        }

                        if (Dt.Rows[i]["Inactivate"].ToString() != Dt1.Rows[i]["Inactivate"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 39, NewStyle);
                        }
                        if (Dt.Rows[i]["Alpha1"].ToString() != Dt1.Rows[i]["Alpha1"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 40, NewStyle);
                        }
                        if (Dt.Rows[i]["Alpha2"].ToString() != Dt1.Rows[i]["Alpha2"].ToString())
                        {
                            GrdAnne1.SetCellStyle(GrdAnne1.Rows.Count - 1, 41, NewStyle);
                        }
                        

                      
                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "Item Revision History";
                        GrdAnne1[1, i] = "Item : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                        GrdAnne1.Rows[1].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedForeColor;
                        GrdAnne1.Rows[1].Style = fixedForeColor;
                    }
                }
                GrdAnne1.Rows[2].Style = fixedColor;
                GrdAnne1.Rows[2].Style = fixedForeColor; 
                GrdAnne1.Cols[3].AllowMerging = false;
                GrdAnne1.Cols[0].AllowMerging = true;
                GrdAnne1.Cols[1].AllowMerging = true;
                GrdAnne1.Cols[2].AllowMerging = true;
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            }
            else if (Cmbtype.Text == "SUBCONTRACTOR PRICE PANEL")
            {
                Dt = BL.PurchaseRevision(TxtItemCode.Text, "SubContract");
                Dt1 = BL.PurchaseRevision(TxtItemCode.Text, "SUBCONTRACTORCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Cols.Count = 15;


                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;


                    GrdAnne1[2, 0] = "Rev No";
                    GrdAnne1.Cols[0].Width = 100;
                    GrdAnne1[2, 1] = "Rev Date";
                    GrdAnne1.Cols[1].Width = 100;
                    GrdAnne1[2, 2] = "Rev Reason";
                    GrdAnne1.Cols[2].Width = 350;
                    GrdAnne1[2, 3] = "SubContract Code";
                    GrdAnne1.Cols[3].Width = 100;
                    GrdAnne1[2, 4] = "SubContract Name";
                    GrdAnne1.Cols[4].Width = 250;
                    GrdAnne1[2, 5] = "Product Code";
                    GrdAnne1.Cols[5].Width = 100;
                    GrdAnne1[2, 6] = "Product Name";
                    GrdAnne1.Cols[6].Width = 400;
                    GrdAnne1[2, 7] = "Operation Code";
                    GrdAnne1.Cols[7].Width = 100;
                    GrdAnne1[2, 8] = "Operation Name";
                    GrdAnne1.Cols[8].Width = 250;
                    GrdAnne1[2, 9] = "Rate";
                    GrdAnne1.Cols[9].Width = 100;
                    GrdAnne1[2, 10] = "ValidTill";
                    GrdAnne1.Cols[10].Width = 100;
                    GrdAnne1[2, 11] = "Revised By";
                    GrdAnne1.Cols[11].Width = 100;
                    GrdAnne1[2, 12] = "Revised Date";
                    GrdAnne1.Cols[12].Width = 100;
                    GrdAnne1[2, 13] = "Approved by";
                    GrdAnne1.Cols[13].Width = 100;
                    GrdAnne1[2, 14] = "Approved Date";
                    GrdAnne1.Cols[14].Width = 100;

                    int RevNo = 0;

                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;

                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevNo"])) && (row.Field<string>("ItemCode") == Convert.ToString(Dt.Rows[i]["ProductCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;

                        }


                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevNo"];
                        if (Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date = Convert.ToDateTime(Dt.Rows[i]["RevDate"]).ToString("dd/MM/yyyy");
                        }
                        if (Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy") != "01/01/1900")
                        {
                            date1 = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = date;
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToString(Dt.Rows[i]["RevReason"]);
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["SubContractCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["SubContractName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["ProductCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["ProductName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["OperationCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["OperationName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["Rate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["ValidTill"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = date1;
                      String SS=  SW.SWGet_NameTwo("UserId", "Tbl_PricePanelApproval", "VendorCode", Dt.Rows[i]["SubContractCode"].ToString(), "RevNo", Dt.Rows[i]["RevNo"].ToString());
                      String SS2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SS);
                      GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SS2);

                      string entrydate = SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString());
                      if (entrydate == "" || entrydate == null)
                      {
                          GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = "";
                      }
                      else
                      {
                          GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", TxtItemCode.Text, "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy");
                      }

                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "Sub Contractor Revision History";
                        GrdAnne1[1, i] = "Sub Contractor : " + TxtItemCode.Text + " - " + TxtItemName.Text;
                        GrdAnne1.Rows[1].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedForeColor;
                        GrdAnne1.Rows[1].Style = fixedForeColor;
                    }
                }
                GrdAnne1.Rows[2].Style = fixedColor;
                GrdAnne1.Rows[2].Style = fixedForeColor; 
                GrdAnne1.Cols[3].AllowMerging = false;
                GrdAnne1.Cols[0].AllowMerging = true;
                GrdAnne1.Cols[1].AllowMerging = true;
                GrdAnne1.Cols[2].AllowMerging = true;
                GrdAnne1.Rows[0].AllowMerging = true;
                GrdAnne1.Rows[1].AllowMerging = true;
                GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            }
            # region SUPPLIER PO
            else if (Cmbtype.Text == "SUPPLIER PO")
            {
                int ColorFlag = 0;
                Dt = BL.PurchaseRevision(TxtItemCode.Text, "SupplierPO");
                Dt1 = BL.PurchaseRevision(TxtItemCode.Text, "SupplierPOCHANGE");
                GrdAnne1.Rows.Count = 3;
                GrdAnne1.Rows.Fixed = 2;
                GrdAnne1.Cols.Count = 22;
                //  GrdAnne1.Cols.Fixed = 3;
                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdAnne1[2, 0] = "Revision No";
                    GrdAnne1.Cols[0].Width = 80;
                    GrdAnne1[2, 1] = "PO No";
                    GrdAnne1.Cols[1].Width = 200;
                    GrdAnne1[2, 2] = "PO Date";

                    GrdAnne1.Cols[2].Width = 80;
                    GrdAnne1[2, 3] = "Supplier Name";
                    GrdAnne1.Cols[3].Width = 200;
                    GrdAnne1[2, 4] = "Item Code";
                    GrdAnne1.Cols[4].Width = 100;
                    GrdAnne1[2, 5] = "Item Name";
                    GrdAnne1.Cols[5].Width = 250;
                    GrdAnne1[2, 6] = "PO Qty";
                    GrdAnne1.Cols[6].Width = 80;
                    GrdAnne1[2, 7] = "Uom";
                    GrdAnne1.Cols[7].Width = 80;
                    GrdAnne1[2, 8] = "Rate";
                    GrdAnne1.Cols[8].Width = 80;
                    GrdAnne1[2, 9] = "Amount";
                    GrdAnne1.Cols[9].Width = 100;
                    GrdAnne1[2, 10] = "SubTotal";
                    GrdAnne1.Cols[10].Width = 100;
                    GrdAnne1[2, 11] = "ServiceTax (%)";
                    GrdAnne1.Cols[11].Width = 100;
                    GrdAnne1[2, 12] = "ServiceTax Amount";
                    GrdAnne1.Cols[12].Width = 100;
                    GrdAnne1[2, 13] = "Tax Type";
                    GrdAnne1.Cols[13].Width = 100;
                    GrdAnne1[2, 14] = "Tax (%)";
                    GrdAnne1.Cols[14].Width = 100;
                    GrdAnne1[2, 15] = "Tax Amount";
                    GrdAnne1.Cols[15].Width = 100;
                    GrdAnne1[2, 16] = "Other Charges";
                    GrdAnne1.Cols[16].Width = 100;
                    GrdAnne1[2, 17] = "Packing Amount";
                    GrdAnne1.Cols[17].Width = 100;
                    GrdAnne1[2, 18] = "Freight";
                    GrdAnne1.Cols[18].Width = 150;
                    GrdAnne1[2, 19] = "Net Amount";
                    GrdAnne1.Cols[19].Width = 100;

                    GrdAnne1[2, 20] = "Revised By";
                    GrdAnne1.Cols[20].Width = 150;
                    GrdAnne1[2, 21] = "Revised Date";
                    GrdAnne1.Cols[21].Width = 100;
                    //GrdAnne1[2, 22] = "Approved by";
                    //GrdAnne1.Cols[22].Width = 100;
                    //GrdAnne1[2, 23] = "Approved Date";
                    //GrdAnne1.Cols[23].Width = 100;

                    int RevNo = 0;
                    string PoNo = "";
                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();

                        //if (i == 0)
                        //{
                        //    PoNo = Convert.ToString(Dt.Rows[i]["PoNo"]);
                        //    ColorFlag = 1;
                        //}
                        //else if (PoNo != Convert.ToString(Dt.Rows[i]["PoNo"]))
                        //{
                        //    PoNo = Convert.ToString(Dt.Rows[i]["PoNo"]);
                        //    if (ColorFlag == 1)
                        //    {
                        //        ColorFlag = 2;
                        //    }
                        //    else if (ColorFlag == 2)
                        //    {
                        //        ColorFlag = 3;
                        //    }
                        //    else if (ColorFlag == 3)
                        //    {
                        //        ColorFlag = 1;
                        //    }
                        //}

                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevisionNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevisionNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;
                        }
                        if (ColorFlag == 1)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }
                        else if (ColorFlag == 2)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc2;  
                        }
                        else if (ColorFlag == 3)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc3;
                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevisionNo"])) && (row.Field<string>("ItemCode") == Convert.ToString(Dt.Rows[i]["ItemCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevisionNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt.Rows[i]["PoNo"];
                        if (Dt.Rows[i]["PoDate"].ToString() == "")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToDateTime(Dt.Rows[i]["PoDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["SupName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["ItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["ItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["POQty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["Rate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["Amount"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["EDAmt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["EDPer"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Dt.Rows[i]["EDAmt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt.Rows[i]["TaxType"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Dt.Rows[i]["TaxPer"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = Dt.Rows[i]["TaxAmt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = Dt.Rows[i]["Charges"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = Dt.Rows[i]["PackFwdAmt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 18] = Dt.Rows[i]["Freight"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 19] = Dt.Rows[i]["NetAmt"];

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 20] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        string entrydate = Convert.ToDateTime(Dt.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");
                      if (entrydate == "" || entrydate == null)
                      {
                          GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = "";
                      }
                      else
                      {
                          GrdAnne1[GrdAnne1.Rows.Count - 1, 21] = Convert.ToDateTime(Dt.Rows[i]["EntryDt"]).ToString("dd/MM/yyyy");
                      }

                                           
                        //String SS = SW.SWGet_NameTwo("UserId", "Tbl_PricePanelApproval", "VendorCode", Dt.Rows[i]["SubContractCode"].ToString(), "RevNo", Dt.Rows[i]["RevNo"].ToString());
                        //String SS2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SS);
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SS2);
                        //GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Convert.ToDateTime(SW.SWGet_NameTwo("EntryDate", "Tbl_PricePanelApproval", "VendorCode", Dt.Rows[i]["SubContractCode"].ToString(), "RevNo", Dt.Rows[i]["RevNo"].ToString())).ToString("dd/MM/yyyy"); ;

                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "SUPPLIER PO Revision History";

                        GrdAnne1[1, i] = "SUPPLIER PO No : " + TxtItemCode.Text;
                        GrdAnne1.Rows[1].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedForeColor;
                        GrdAnne1.Rows[1].Style = fixedForeColor; 
                    }
                    GrdAnne1.Rows[2].Style = fixedColor;
                    GrdAnne1.Rows[2].Style = fixedForeColor; 
                    GrdAnne1.Cols[3].AllowMerging = false;
                    GrdAnne1.Cols[0].AllowMerging = true;
                    GrdAnne1.Cols[1].AllowMerging = true;
                    GrdAnne1.Cols[2].AllowMerging = true;
                    GrdAnne1.Rows[0].AllowMerging = true;
                    GrdAnne1.Rows[1].AllowMerging = true;
                    GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdAnne1.Cols[3].AllowMerging = true;
                }
            }
            #endregion
            # region SUBCONTRACTOR PO
            else if (Cmbtype.Text == "SUBCONTRACTOR PO")
            {

                int ColorFlag = 0;
                Dt = BL.PurchaseRevision(TxtItemCode.Text, "SubContractPO");
                Dt1 = BL.PurchaseRevision(TxtItemCode.Text, "SubcontractorPOCHANGE");
                GrdAnne1.Rows.Fixed = 3;
                GrdAnne1.Rows.Count = 3;
              

                GrdAnne1.Cols.Count = 17;
                //  GrdAnne1.Cols.Fixed = 3;
                if (Dt.Rows.Count > 0)
                {
                    GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdAnne1[2, 0] = "Revision No";
                    GrdAnne1.Cols[0].Width = 80;
                    GrdAnne1[2, 1] = "PO No";
                    GrdAnne1.Cols[1].Width = 200;
                    GrdAnne1[2, 2] = "PO Date";
                    GrdAnne1.Cols[2].Width = 80;
                    GrdAnne1[2, 3] = "SubContractor Name";
                    GrdAnne1.Cols[3].Width = 200;
                    GrdAnne1[2, 4] = "Item Code";
                    GrdAnne1.Cols[4].Width = 100;
                    GrdAnne1[2, 5] = "Item Name";
                    GrdAnne1.Cols[5].Width = 250;
                    GrdAnne1[2, 6] = "Qty";
                    GrdAnne1.Cols[6].Width = 80;
                    GrdAnne1[2, 7] = "Uom";
                    GrdAnne1.Cols[7].Width = 80;
                    GrdAnne1[2, 8] = "Rate";
                    GrdAnne1.Cols[8].Width = 100;
                    GrdAnne1[2, 9] = "Amount";
                    GrdAnne1.Cols[9].Width = 100;
                    GrdAnne1[2, 10] = "SubTotal";
                    GrdAnne1.Cols[10].Width = 100;
                    GrdAnne1[2, 11] = "Tax (%)";
                    GrdAnne1.Cols[11].Width = 100;
                    GrdAnne1[2, 12] = "Tax Amount";
                    GrdAnne1.Cols[12].Width = 100;
                    GrdAnne1[2, 13] = "Freight";
                    GrdAnne1.Cols[13].Width = 150;
                    GrdAnne1[2, 14] = "Net Amount";
                    GrdAnne1.Cols[14].Width = 100;

                    GrdAnne1[2, 15] = "Revised By";
                    GrdAnne1.Cols[15].Width = 150;
                    GrdAnne1[2, 16] = "Revised Date";
                    GrdAnne1.Cols[16].Width = 100;

                    int RevNo = 0;

                    string PoNo = "";
                    DataTable Found1 = new DataTable();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        //if (i == 0)
                        //{
                        //    PoNo = Convert.ToString(Dt.Rows[i]["PoNo"]);
                        //    ColorFlag = 1;
                        //}
                        //else if (PoNo != Convert.ToString(Dt.Rows[i]["PoNo"]))
                        //{
                        //    PoNo = Convert.ToString(Dt.Rows[i]["PoNo"]);
                        //    if (ColorFlag == 1)
                        //    {
                        //        ColorFlag = 2;
                        //    }
                        //    else if (ColorFlag == 2)
                        //    {
                        //        ColorFlag = 3;
                        //    }
                        //    else if (ColorFlag == 3)
                        //    {
                        //        ColorFlag = 1;
                        //    }
                        //}

                        if (RevNo != Convert.ToInt16(Dt.Rows[i]["RevisionNo"]))
                        {
                            RevNo = Convert.ToInt16(Dt.Rows[i]["RevisionNo"]);
                            GrdAnne1.Rows.Add();
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 2].Style = cc;
                        }
                        if (ColorFlag == 1)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }
                        else if (ColorFlag == 2)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc2;
                        }
                        else if (ColorFlag == 3)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc3;
                        }
                        var Results1 = from row in Dt1.AsEnumerable()
                                       where ((row.Field<int>("RevNo") == Convert.ToInt16(Dt.Rows[i]["RevisionNo"])) && (row.Field<string>("ItemCode") == Convert.ToString(Dt.Rows[i]["ItemCode"])))
                                       select row;
                        Found1.Rows.Clear();
                        if (Results1.Any())
                        {
                            Found1 = Results1.CopyToDataTable();
                        }
                        if (Found1.Rows.Count > 0)
                        {
                            GrdAnne1.Rows[GrdAnne1.Rows.Count - 1].Style = cc1;
                        }

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = Dt.Rows[i]["RevisionNo"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = Dt.Rows[i]["PoNo"];
                        if (Dt.Rows[i]["PODt"].ToString() == "")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = Convert.ToDateTime(Dt.Rows[i]["PODt"].ToString()).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = Dt.Rows[i]["SCName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = Dt.Rows[i]["ItemCode"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Dt.Rows[i]["ItemName"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = Dt.Rows[i]["Qty"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt.Rows[i]["UOM"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Dt.Rows[i]["Rate"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = Dt.Rows[i]["Amount"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = Dt.Rows[i]["GrandTotal"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = Dt.Rows[i]["TaxPer"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = Dt.Rows[i]["TaxAmt"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt.Rows[i]["Fright"];
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 14] = Dt.Rows[i]["NetAmount"];

                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Dt.Rows[i]["EmployeeCode"].ToString());
                        string entrydate = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        if (entrydate == "" || entrydate == null)
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 16] = Convert.ToDateTime(Dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }                     
                    }

                    for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                    {
                        GrdAnne1[0, i] = "SUBCONTRACTOR PO Revision History";
                        GrdAnne1[1, i] = "SUBCONTRACTOR PO No: " + TxtItemCode.Text;
                        GrdAnne1.Rows[1].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedColor;
                        GrdAnne1.Rows[0].Style = fixedForeColor;
                        GrdAnne1.Rows[1].Style = fixedForeColor; 
                    }
                    GrdAnne1.Rows[2].Style = fixedColor;
                    GrdAnne1.Rows[2].Style = fixedForeColor; 
                    GrdAnne1.Cols[3].AllowMerging = false;
                    GrdAnne1.Cols[0].AllowMerging = true;
                    GrdAnne1.Cols[1].AllowMerging = true;
                    GrdAnne1.Cols[2].AllowMerging = true;
                    GrdAnne1.Rows[0].AllowMerging = true;
                    GrdAnne1.Rows[1].AllowMerging = true;
                    GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    GrdAnne1.Cols[3].AllowMerging = true;

                }
            }
            #endregion
            // GrdAnne1.Cols[2].Width = 300;

            //  GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        }






        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            Cmbtype.SelectedIndex = -1;
            GrdAnne1.Rows.Count = 0;
            TxtItemCode.Text = "";
            TxtItemName.Text = "";
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (Cmbtype.Text == "SUPPLIER PRICE PANEL" || Cmbtype.Text == "SUBCONTRACTOR PRICE PANEL" || Cmbtype.Text == "ITEM")
            {
                if (GrdAnne1.Rows.Count == 0 || TxtItemCode.Text == "")
                {
                    MessageBox.Show("Please Process a type to Export Excel");
                }
                else
                {
                    SaveFileDialog sfd = new SaveFileDialog();
                    sfd.Filter = "Excel (*.xls)|*.xls";
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                        System.Diagnostics.Process.Start(sfd.FileName);
                    }
                }
            }
            else
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void Cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtItemCode.Text = "";
            TxtItemName.Text = "";
            if (Cmbtype.Text == "SUPPLIER PRICE PANEL" || Cmbtype.Text == "SUBCONTRACTOR PRICE PANEL")
            {
                label2.Visible = false;
                lblPo.Visible = false;
                LblSupCode.Visible = true;
                TxtItemName.Visible = true;
                GrdAnne1.Rows.Count = 1;
            }
            else if (Cmbtype.Text == "ITEM")
            {
                LblSupCode.Visible = false;
                lblPo.Visible = false;
                label2.Visible = true;
                TxtItemName.Visible = true;
                GrdAnne1.Rows.Count = 1;
            }
            else if (Cmbtype.Text == "SUPPLIER PO" || Cmbtype.Text == "SUBCONTRACTOR PO")
            {
                TxtItemName.Visible = false;
                label2.Visible = false;
                lblPo.Visible = true;
                LblSupCode.Visible = false;
                GrdAnne1.Rows.Count = 1;
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            LblHelpSpec.Visible = false;
        }
    }
}

