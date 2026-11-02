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
    public partial class FrmStockTransferInReport : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmStockTransferInReport()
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
                        string str = "select distinct a.LocationCode,c.LocationName from Tbl_StockInwardNoteHd a,Tbl_StockInwardNoteDt b, tbl_location c where a.StockInwardNo=b.StockInwardNo and a.LocationCode=c.LocationCode  and a.StockInwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtInvoiceNo.Text != "")
                        {
                            str = str + "and" + " " + "a.StockTransferNo=" + "'" + TxtInvoiceNo.Text + "'";
                        }
                        if (TxtStockInward.Text != "")
                        {
                            str = str + "and" + " " + "a.StockInwardNo=" + "'" + TxtStockInward.Text + "'";
                        }

                        if (TxtProdCode.Text != "")
                        {
                            str = str + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }

                        SW.SWComSearch(str, "Location", " a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
 

                        break;

                    case "StockInward":
                        string str1 = "select distinct a.StockInwardNo,a.StockInwardDate from Tbl_StockInwardNoteHd a,Tbl_StockInwardNoteDt b where a.StockInwardNo=b.StockInwardNo  and a.StockInwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtInvoiceNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.StockInwardNo=" + "'" + TxtInvoiceNo.Text + "'";
                        }
                        if (TxtLocationCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtProdCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "StockInward", " a.StockInwardNo", "a.StockInwardDate", this, "where", "Stock Inward No", "Stock Inward Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
 

                        break;

                    case "Invoice":
                          string str2 = "select distinct a.StockTransferNo ,a.StockTransferDate from Tbl_StockInwardNoteHd a,Tbl_StockInwardNoteDt b where a.StockInwardNo=b.StockInwardNo  and a.StockInwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                          if (TxtStockInward.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.StockInwardNo=" + "'" + TxtStockInward.Text + "'";
                        }
                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtProdCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "Invoice", " a.StockTransferNo", "a.StockTransferDate", this, "where", "Invoice No", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
 
                       

                        break;

                    case "Item":
                        string str3 = "select distinct b.ItemCode ,c.ItemName,C.CustomerPartNo from Tbl_StockInwardNoteHd a,Tbl_StockInwardNoteDt b ,Tbl_ItemHd c where a.StockInwardNo=b.StockInwardNo and b.ItemCode=c.ItemCode and a.StockInwardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                          if (TxtStockInward.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.StockInwardNo=" + "'" + TxtStockInward.Text + "'";
                        }
                        if (TxtLocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }

                        if (TxtInvoiceNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.StockTransferNo=" + "'" + TxtInvoiceNo.Text + "'";
                        }

                        SW.SWComSearch(str3, "Item", " b.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
 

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

                    case "StockInward":
                        TxtStockInward.Text = FrmView.listvar;;
                       
                        break;

                    case "Item":
                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        break;

                    case "Invoice":
                        TxtInvoiceNo.Text = FrmView.listvar;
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
                GrdInv.Cols = 21;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //int licolwidth = 0;
                dtM = Bl.SelectStockInRpt(TxtLocationCode.Text, TxtStockInward.Text, "", TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed");
                //dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                double TranQty = 0.00, RecvQty = 0.00, ShortQty = 0.00, Amount = 0.00, EdAmount = 0.00, SaleTaxAmount = 0.00, TotalAmount = 0.00;
                if (dtM.Rows.Count > 0)
                {
                    //GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Location Code";
                    GrdInv[0, 1] = "Location Name";
                    GrdInv[0, 2] = "Stock Inward No";
                    GrdInv[0, 3] = "Stock Inward Date";
                    GrdInv[0, 4] = "Category";
                    GrdInv[0, 5] = "Item Code";
                    GrdInv[0, 6] = "Item Name";
                    GrdInv[0, 7] = "Model";
                    GrdInv[0, 8] = "Transfer Qty";
                    GrdInv[0, 9] = "Received Qty";
                    GrdInv[0, 10] = "Shortage Qty";
                    GrdInv[0, 11] = "Unit Price";
                    GrdInv[0, 12] = "Amount";
                    GrdInv[0, 13] = "From Location";
                    GrdInv[0, 14] = "Invoice No";
                    GrdInv[0, 15] = "Invoice Date";                  
                    GrdInv[0, 16] = "ED %";
                    GrdInv[0, 17] = "ED Amount";
                    GrdInv[0, 18] = "Sale Tax %";
                    GrdInv[0, 19] = "Sale Tax Amount";
                    GrdInv[0, 20] = "Total Amount";
               
                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 100);
                    GrdInv.set_ColWidth(1, 150);
                    GrdInv.set_ColWidth(2, 200);
                    GrdInv.set_ColWidth(3, 100);
                    GrdInv.set_ColWidth(4, 100);
                    GrdInv.set_ColWidth(5, 100);
                    GrdInv.set_ColWidth(6, 200);
                    GrdInv.set_ColWidth(7, 100);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 100);
                    GrdInv.set_ColWidth(10, 100);
                    GrdInv.set_ColWidth(11, 100);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 200);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 100);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                 
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;                    
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["StockInwardNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["StockInwardDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["SubGroupName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["ItemCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["Model"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["ReceivedQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["PndQty"].ToString();
                       // GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["Quantity"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Rate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["amount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = Convert.ToDateTime(dtM.Rows[i]["StockTransferDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["RateOfTax"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["TaxAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["TotalAmount"].ToString();
                        TranQty = TranQty + Convert.ToDouble(dtM.Rows[i]["ReceivedQty"].ToString());
                        RecvQty=RecvQty+ Convert.ToDouble(dtM.Rows[i]["ReceivedQty"].ToString());
                        Amount = Amount + Convert.ToDouble(dtM.Rows[i]["amount"].ToString());
                        EdAmount = EdAmount + Convert.ToDouble(dtM.Rows[i]["EDAmount"].ToString());
                        SaleTaxAmount = SaleTaxAmount + Convert.ToDouble(dtM.Rows[i]["TaxAmount"].ToString());
                        TotalAmount = TotalAmount + Convert.ToDouble(dtM.Rows[i]["TotalAmount"].ToString());
                        j++;
                    }
                     GrdInv.Rows = GrdInv.Rows + 1;
                     GrdInv[GrdInv.Rows - 1, 0] = "TOTAL";
                     GrdInv[GrdInv.Rows - 1, 8]=TranQty.ToString();
                     GrdInv[GrdInv.Rows - 1, 9]=RecvQty.ToString();
                     GrdInv[GrdInv.Rows - 1, 12]=Amount.ToString();
                     GrdInv[GrdInv.Rows - 1, 17]=EdAmount.ToString();
                     GrdInv[GrdInv.Rows - 1, 19]=SaleTaxAmount.ToString();
                     GrdInv[GrdInv.Rows - 1, 20] = TotalAmount.ToString();
                     GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                     GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.CadetBlue);
                     GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.Black);
                   
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport1();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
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

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Invoice");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
            FrmV.Show(this);
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;

            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Invoice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Invoice");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtInvoiceNo_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtInvoiceNo_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtStockInward_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("StockInward");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
            FrmV.Show(this);
        }

        private void TxtStockInward_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("StockInward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtStockInward_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("StockInward");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                    FrmV.Show(this);
                    e.Handled = true;              
            }
        }

        private void TxtStockInward_Enter(object sender, EventArgs e)
        {
            lblStkHelp.Visible = true;
        }

        private void TxtStockInward_Leave(object sender, EventArgs e)
        {
            lblStkHelp.Visible = false;
        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
            FrmV.Show(this);
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockTransferInRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtProdCode_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtProdCode_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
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
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtStockInward.Clear();
            TxtInvoiceNo.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }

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

       

       
    }
}
