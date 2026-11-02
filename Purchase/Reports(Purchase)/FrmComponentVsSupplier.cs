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
    public partial class FrmComponentVsSupplier : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        public static string Supplier = "";
        public static string SupplierName = "";
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }
        public FrmComponentVsSupplier()
        {
            InitializeComponent();
        }
        private void LoadReport()
        {


            if (CmbCom.Text == "Component Vs Supplier")
            {
                lblvend.Visible = true;
                txtVendorCode.Visible = true;
                txtVendorName.Visible = true;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                GrdCom.Rows.Count = 1;

                if (txtItemCode.Text == "")
                {
                    MessageBox.Show("Item Code Should Be Must");
                    return;
                }
                
                
                DataTable dt = new DataTable();
                DataTable Dt1 = new DataTable();
              
                DataTable Dt2 = new DataTable();
                dt = BL.SelectComponentVsSupplier(MdlAuto.StrAccYear, txtVendorCode.Text,txtItemCode.Text, "BtnProcess","");
                if (dt.Rows.Count > 0)
                {


                    GrdCom.Rows.Count = 1;
                    GrdCom.Rows.Fixed = 3;
                    GrdCom.Cols.Count = 8;                 

                    GrdCom[0, 0] = "SI NO";
                    GrdCom[0, 1] = "Vendor Code";
                    GrdCom[0, 2] = "Vendor Name";
                    GrdCom[0, 3] = "Last PoNo";
                    GrdCom[0, 4] = "Last PoDate";
                    GrdCom[0, 5] = "Last GRNNo";
                    GrdCom[0, 6] = "Last GRNDate";
                    GrdCom[0, 7] = "Rate";
                    
                    GrdCom.Cols[0].Width = 50;
                    GrdCom.Cols[1].Width = 150;
                    GrdCom.Cols[2].Width = 200;
                    GrdCom.Cols[3].Width = 250;
                    GrdCom.Cols[4].Width = 150;
                    GrdCom.Cols[5].Width = 250;
                    GrdCom.Cols[6].Width = 150;
                    GrdCom.Cols[7].Width = 150;


                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCom.Rows.Add();
                        GrdCom[GrdCom.Rows.Count - 1, 1] = dt.Rows[i]["VendorCode"].ToString();
                        GrdCom[GrdCom.Rows.Count - 1, 2] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["VendorCode"].ToString());

                        Dt1 = BL.SelectComponentVsSupplier(MdlAuto.StrAccYearNew, dt.Rows[i]["VendorCode"].ToString(), txtItemCode.Text, "BtnProcess1","");                  
                        if (Dt1.Rows.Count > 0)
                        {
                            GrdCom[GrdCom.Rows.Count - 1, 3] = Dt1.Rows[0]["PoNo"].ToString();
                            if (Convert.ToString(Dt1.Rows[0]["podate"].ToString()) == "")
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 4] = "";
                            }
                            else
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 4] = Convert.ToDateTime(Dt1.Rows[0]["podate"]).ToString("dd/MM/yyyy");
                            }

                        }


                        Dt2 = BL.SelectComponentVsSupplier(MdlAuto.StrAccYearNew, dt.Rows[i]["VendorCode"].ToString(), txtItemCode.Text, "BtnProcess2","");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdCom[GrdCom.Rows.Count - 1, 5] = Dt2.Rows[0]["GRNno"].ToString();
                            if (Convert.ToString(Dt2.Rows[0]["GRNDate"].ToString()) == "")
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 6] = "";
                            }
                            else
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 6] = Convert.ToDateTime(Dt2.Rows[0]["GRNDate"]).ToString("dd/MM/yyyy");
                            }

                        }
                        GrdCom[GrdCom.Rows.Count - 1, 7] = dt.Rows[i]["Rate"].ToString();

                    }               
                }
                SW.SWRowHeaderNocomp(GrdCom);
            }

            else if (CmbCom.Text == "Component Pricing History")
            {
              
                DataTable ItemDt = new DataTable();
                DataTable ItemDt1 = new DataTable();
                DataTable ItemDt2 = new DataTable();
                lblvend.Visible = false;
                txtVendorCode.Visible = false;
                txtVendorName.Visible = false;
                GrdCom.SendToBack();
                GridTrade.BringToFront();
                GridTrade.Cols = 9;
                GridTrade.Rows = 1;
                if (txtItemCode.Text == "")
                {
                    ItemDt = BL.SelectComponentVsSupplier("", "", "", "GetItem","");
                   
                }
                else
                {
                    ItemDt = BL.SelectComponentVsSupplier("", "", txtItemCode.Text, "GetItem","");
                }
                if (txtItemCode.Text == "")
                {
                    ItemDt1 = BL.SelectComponentVsSupplier("", "","", "GetItemVSVendor","");
                 
                }
                else
                {
                    ItemDt1 = BL.SelectComponentVsSupplier("", "", txtItemCode.Text, "GetItemVSVendor","");
                }
                if (ItemDt.Rows.Count > 0)
                 {
                     GrdCom.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                     GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                     GridTrade.Tree.Style = TreeStyleFlags.CompleteLeaf;
                     GridTrade.Tree.Column = 0;
                     //set merging, dragging and freezing permissions
                     GridTrade.AllowMerging = AllowMergingEnum.RestrictCols;
                     GridTrade.AllowDragging = AllowDraggingEnum.Columns;
                     GridTrade.AllowFreezing = AllowFreezingEnum.Both;
                     GridTrade.AutoSizeCols();


                     GridTrade[0, 0] = "Item Code";
                     GridTrade[0, 1] = "Item Name";
                     GridTrade[0, 2] = "Supplier Code";
                     GridTrade[0, 3] = "Supplier Name";
                     GridTrade[0, 4] = "Price";
                     GridTrade[0, 5] = "Valid Date";
                     GridTrade[0, 6] = "Price Change Reason";
                     GridTrade[0, 7] = "Approved By";
                     GridTrade[0, 8] = "Revision Date";

                     GridTrade.OutlineCol = 0;

                     GridTrade.set_ColWidth(0, 175);
                     GridTrade.set_ColWidth(1, 225);
                     GridTrade.set_ColWidth(2, 150);
                     GridTrade.set_ColWidth(3, 250);
                     GridTrade.set_ColWidth(4, 150);
                     GridTrade.set_ColWidth(5, 150);
                     GridTrade.set_ColWidth(6, 250);
                     GridTrade.set_ColWidth(7, 200);
                     GridTrade.set_ColWidth(8, 200);
                     int j = 0;
                     for (int i = 0; i < ItemDt.Rows.Count; i++)
                     {

                         GridTrade.Rows = GridTrade.Rows + 1;
                         GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                         GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                         GridTrade[GridTrade.Rows - 1, 0] = ItemDt.Rows[i]["ItemCode"].ToString();
                         GridTrade[GridTrade.Rows - 1, 1] = ItemDt.Rows[i]["ItemName"].ToString();
                         GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
                         //GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.LightCoral);
                         GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, Color.Black);
                         //double Value = 0.00, Value1 = 0.00, Value2 = 0.00, Value3 = 0.00;
                         int count = 0;
                         if (ItemDt1.Rows.Count > 0)
                         {

                             for (int k = 0; k < ItemDt1.Rows.Count; k++)
                             {
                                 if (ItemDt.Rows[i]["ItemCode"].ToString() == ItemDt1.Rows[k]["ItemCode"].ToString())
                                 {
                                     GridTrade.Rows = GridTrade.Rows + 1;
                                     GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                     if (Supplier == ItemDt1.Rows[k]["SupplierCode"].ToString())
                                     {
                                         GridTrade[GridTrade.Rows - 1, 2] = "";
                                     }
                                     else
                                     {

                                         GridTrade[GridTrade.Rows - 1, 2] = ItemDt1.Rows[k]["SupplierCode"].ToString();
                                     }

                                      Supplier = ItemDt1.Rows[k]["SupplierCode"].ToString();
                                      if (SupplierName == ItemDt1.Rows[k]["PartyName"].ToString())
                                      {
                                          GridTrade[GridTrade.Rows - 1, 3] = "";
                                      }
                                      else
                                      {

                                          GridTrade[GridTrade.Rows - 1, 3] = ItemDt1.Rows[k]["PartyName"].ToString();
                                      }

                                      SupplierName = ItemDt1.Rows[k]["PartyName"].ToString();
                                     //GridTrade[GridTrade.Rows - 1, 3] = ItemDt1.Rows[k]["PartyName"].ToString();
                                     GridTrade[GridTrade.Rows - 1, 4] = ItemDt1.Rows[k]["Rate"].ToString();
                                     if (!string.IsNullOrEmpty(ItemDt1.Rows[k]["ValidTill"].ToString()))
                                     {
                                         GridTrade[GridTrade.Rows - 1, 5] = Convert.ToDateTime(ItemDt1.Rows[k]["ValidTill"]).ToString("dd/MM/yyyy");
                                     }


                                     if (ItemDt1.Rows[k]["RevReason"].ToString() == "")
                                     {
                                         GridTrade[GridTrade.Rows - 1, 6] = "";
                                     }
                                     else
                                     {
                                         GridTrade[GridTrade.Rows - 1, 6] = ItemDt1.Rows[k]["RevReason"].ToString();
                                     }
                                     GridTrade[GridTrade.Rows - 1, 7]=SW.SWGet_NameTwo("UserId","Tbl_PricePanelApproval","VendorCode", ItemDt1.Rows[k]["SupplierCode"].ToString(),"RevNo",ItemDt1.Rows[k]["RevNo"].ToString());

                                     if (!string.IsNullOrEmpty(ItemDt1.Rows[k]["RevDate"].ToString()))
                                     {
                                         GridTrade[GridTrade.Rows - 1, 8] = Convert.ToDateTime(ItemDt1.Rows[k]["RevDate"]).ToString("dd/MM/yyyy");
                                     }
                                     

                                     count = count + 1;
                                 }
                                 
                             }

                         }
                         Supplier = "";
                         SupplierName = "";
                         
                     }
                     
                     j++;
                 }
                 else
                 {
                     MessageBox.Show("No Data in Selected Category", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                 }
                 for (int i = 1; i < GridTrade.Rows - 1; i++)
                 {
                     if (GridTrade.get_IsSubtotal(i) != true)
                     {
                         GridTrade.set_IsCollapsed(i, true);
                     }
                 }


            }
            else if (CmbCom.Text == "Supplier Vs Component")
            {
                lblvend.Visible = true;
                txtVendorCode.Visible = true;
                txtVendorName.Visible = true;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                GrdCom.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();
                dt = BL.SelectComponentVsSupplier(MdlAuto.StrAccYear, txtVendorCode.Text, txtItemCode.Text, "BtnProcess3","");
                if (dt.Rows.Count > 0)
                {

                    GrdCom.Rows.Count = 1;
                    GrdCom.Rows.Fixed = 3;
                    GrdCom.Cols.Count = 8;

                    GrdCom[0, 0] = "SI NO";
                    GrdCom[0, 1] = "Item Code";
                    GrdCom[0, 2] = "Item Name";
                    GrdCom[0, 3] = "Last PoNo";
                    GrdCom[0, 4] = "Last PoDate";
                    GrdCom[0, 5] = "Last GRNNo";
                    GrdCom[0, 6] = "Last GRNDate";
                    GrdCom[0, 7] = "Rate";

                    GrdCom.Cols[0].Width = 50;
                    GrdCom.Cols[1].Width = 150;
                    GrdCom.Cols[2].Width = 200;
                    GrdCom.Cols[3].Width = 250;
                    GrdCom.Cols[4].Width = 150;
                    GrdCom.Cols[5].Width = 250;
                    GrdCom.Cols[6].Width = 150;
                    GrdCom.Cols[7].Width = 150;


                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCom.Rows.Add();
                        GrdCom[GrdCom.Rows.Count - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        GrdCom[GrdCom.Rows.Count - 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());

                        Dt1 = BL.SelectComponentVsSupplier(MdlAuto.StrAccYear, txtVendorCode.Text, dt.Rows[i]["ItemCode"].ToString(), "Btnprocess4","");
                        if (Dt1.Rows.Count > 0)
                        {
                            GrdCom[GrdCom.Rows.Count - 1, 3] = Dt1.Rows[0]["PoNo"].ToString();
                            if (Convert.ToString(Dt1.Rows[0]["podate"].ToString()) == "")
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 4] = "";
                            }
                            else
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 4] = Convert.ToDateTime(Dt1.Rows[0]["podate"]).ToString("dd/MM/yyyy");
                            }

                        }

                        Dt2 = BL.SelectComponentVsSupplier(MdlAuto.StrAccYear, txtVendorCode.Text, dt.Rows[i]["ItemCode"].ToString(), "Btnprocess5","");
                        if (Dt2.Rows.Count > 0)
                        {
                            GrdCom[GrdCom.Rows.Count - 1, 5] = Dt2.Rows[0]["GRNno"].ToString();
                            if (Convert.ToString(Dt2.Rows[0]["GRNDate"].ToString()) == "")
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 6] = "";
                            }
                            else
                            {
                                GrdCom[GrdCom.Rows.Count - 1, 6] = Convert.ToDateTime(Dt2.Rows[0]["GRNDate"]).ToString("dd/MM/yyyy");
                            }

                        }
                        GrdCom[GrdCom.Rows.Count - 1, 7] = dt.Rows[i]["Rate"].ToString();

                    }
                    SW.SWRowHeaderNocomp(GrdCom);
                }
            }
            else
            {
                GrdCom.Rows.Count = 1;
                lblvend.Visible = true;
                txtVendorCode.Visible = true;
                txtVendorName.Visible = true;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                DataTable dt = new DataTable();
                DataTable Dt1 = new DataTable();
                DataTable Dt2 = new DataTable();
                dt = BL.SelectComponentVsSupplier(MdlAuto.StrAccYear, "", txtItemCode.Text, "Btnprocess6","");
                if (dt.Rows.Count > 0)
                {


                    GrdCom.Rows.Count = 1;
                    GrdCom.Rows.Fixed = 3;
                    GrdCom.Cols.Count = 4;

                    GrdCom[0, 0] = "SI NO";
                    GrdCom[0, 1] = "FG Code";
                    GrdCom[0, 2] = "FG Name";
                    GrdCom[0, 3] = "Norms";


                    GrdCom.Cols[0].Width = 50;
                    GrdCom.Cols[1].Width = 150;
                    GrdCom.Cols[2].Width = 200;
                    GrdCom.Cols[3].Width = 100;

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCom.Rows.Add();
                        GrdCom[GrdCom.Rows.Count - 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        GrdCom[GrdCom.Rows.Count - 1, 2] = dt.Rows[i]["ItemName"].ToString();
                        GrdCom[GrdCom.Rows.Count - 1, 3] = dt.Rows[i]["Norms"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdCom);
                }

            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ComponentSupplier":

                    SW.SWComSearch("Marketcallsearch1", "ComponentSupplier", "ComponentSupplier", MdlAuto.StrAccYear, txtItemCode.Text, "", "", "", "", "", "", "");
                    break;

                case "ComponentItem":
                    if (CmbCom.Text == "Component Vs Supplier")
                    {
                        SW.SWComSearch("Marketcallsearch1", "Componentitem", "ComponentItem", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    }
                    else if (CmbCom.Text == "Supplier Vs Component")
                    {
                        SW.SWComSearch("Marketcallsearch1", "Componentitem1", "ComponentItem", MdlAuto.StrAccYear, txtVendorCode.Text, "", "", "", "", "", "", "");
                    }
                    else if (CmbCom.Text == "Component Vs FG Product")
                    {
                        SW.SWComSearch("Marketcallsearch1", "FGItem", "ComponentItem","","", "", "", "", "", "", "", "");
                    }


                    break;
                case "ComponentPriceItem":
                    if (CmbCom.Text == "Component Pricing History")
                    {
                        SW.SWComSearch("Marketcallsearch1", "ComponentPriceItem", "ComponentPriceItem", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    }
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ComponentSupplier":
                    txtVendorCode.Text = FrmViewNew.listvar;
                    txtVendorName.Text = FrmViewNew.ListSubVar;
                 
                    break;
                case "ComponentItem":
                    txtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "ComponentPriceItem":
                    txtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }
        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Supplier Vs Component")
                {
                    if (txtVendorCode.Text != "")
                    {
                        Callsearch("ComponentItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Enter the Vendor", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else if (CmbCom.Text == "Component Pricing History")
                {
                    Callsearch("ComponentPriceItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                    FrmV.ShowDialog(this);

                }


                else
                {
                    Callsearch("ComponentItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void txtVendorName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Component Vs Supplier")
                {
                    if (txtItemCode.Text != "")
                    {

                        Callsearch("ComponentSupplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Enter the ItemCode", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                }
                else
                {
                    Callsearch("ComponentSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                    FrmV.ShowDialog(this);
                }

            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbCom.Text != "Select")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void CmbCom_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbCom.Text == "Component Vs Supplier")
            {
                txtItemCode.Clear();
                TxtItemName.Clear();
                txtVendorCode.Clear();
                txtVendorName.Clear();
                txtVendorName.Visible = true;
                txtVendorCode.Visible = true;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                GrdCom.Rows.Count = 0;
                GrdCom.Rows.Count = 1;
                lblvend.Visible = true;

            }
            else if (CmbCom.Text == "Supplier Vs Component")
            {
                txtItemCode.Clear();
                TxtItemName.Clear();
                txtVendorCode.Clear();
                txtVendorName.Clear();
                txtVendorName.Visible = true;
                txtVendorCode.Visible = true;
                lblvend.Visible = true;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                GrdCom.Rows.Count = 0;
                GrdCom.Rows.Count = 1;
            }
            else if (CmbCom.Text == "Component Vs FG Product")
            {
                txtItemCode.Clear();
                TxtItemName.Clear();
                txtVendorCode.Clear();
                txtVendorName.Clear();
                txtVendorName.Visible = false;
                txtVendorCode.Visible = false;
                lblvend.Visible = false;
                GrdCom.BringToFront();
                GridTrade.SendToBack();
                GrdCom.Rows.Count = 0;
                GrdCom.Rows.Count = 1;
            }
            else if (CmbCom.Text == "Component Pricing History")
            {
                txtItemCode.Clear();
                TxtItemName.Clear();
                txtVendorCode.Clear();
                txtVendorName.Clear();
                txtVendorName.Visible = false;
                txtVendorCode.Visible = false;
                lblvend.Visible = false;
                GrdCom.SendToBack();
                GridTrade.BringToFront();
                GridTrade.Rows = 1;
                GrdCom.Rows.Count = 0;
                GrdCom.Rows.Count = 1;
            }


        }

        private void FrmComponentVsSupplier_Load(object sender, EventArgs e)
        {
            LblF11.Visible = false;
            LblF12.Visible = false;
            CmbExport.SelectedIndex = 0;
            CmbExport.Enabled = false;
            CmbCom.SelectedIndex = 0;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                if (CmbCom.Text != "Component Pricing History")
                {
                    GrdCom.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
                else
                {
                    GridTrade.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            if (CmbCom.Text != "Component Pricing History")
            {
                PrintDocument pd = GrdCom.PrintParameters.PrintDocument;
                pd.DefaultPageSettings.Landscape = true;
                Margins m = pd.DefaultPageSettings.Margins;
                m.Left = 25;
                m.Right = 25;
                m.Top = 25;
                m.Bottom = 25;
                GrdCom.PrintGrid("Subtotals",
                    PrintGridFlags.ShowPreviewDialog |
                    PrintGridFlags.FitToPage);
            }
            else
            {
                PrintDocument pd = GridTrade.PrintParameters.PrintDocument;
                pd.DefaultPageSettings.Landscape = true;
                Margins m = pd.DefaultPageSettings.Margins;
                m.Left = 25;
                m.Right = 25;
                m.Top = 25;
                m.Bottom = 25;
                GridTrade.PrintGrid("Subtotals",
                    PrintGridFlags.ShowPreviewDialog |
                    PrintGridFlags.FitToPage);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdCom.Rows.Count = 0;
            GrdCom.Rows.Count = 1;
            txtVendorName.Clear();
            txtVendorCode.Clear();
            txtItemCode.Clear();
            TxtItemName.Clear();
            CmbCom.SelectedIndex = 0;
            GridTrade.Rows = 1;
              
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            LblF12.Visible = true;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            LblF12.Visible = false;
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
             if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Supplier Vs Component")
                {
                    if (txtVendorCode.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ComponentItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter the Vendor", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else if (CmbCom.Text == "Component Pricing History")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ComponentPriceItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ComponentItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
       
        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Supplier Vs Component")
                {
                    if (txtVendorCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("ComponentItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter the Vendor", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }

                else if (CmbCom.Text == "Component Pricing History")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ComponentPriceItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                    }
                }
                else
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ComponentItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
         
        private void txtVendorName_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void txtVendorName_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }
        
        private void txtVendorName_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Component Vs Supplier")
                {
                    if (txtItemCode.Text != "")
                    {

                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {

                            Callsearch("ComponentSupplier");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter the ItemCode", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("ComponentSupplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void txtVendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
             if (CmbCom.Text != "Select")
            {
                if (CmbCom.Text == "Component Vs Supplier")
                {
                    if (txtItemCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("ComponentSupplier");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Enter the ItemCode", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }

                }
                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ComponentSupplier");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ComponentsVsSupplier");
                        FrmV.ShowDialog(this);
                    }
                }

            }
            else
            {
                MessageBox.Show("Choose the Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        

       
    }
}
