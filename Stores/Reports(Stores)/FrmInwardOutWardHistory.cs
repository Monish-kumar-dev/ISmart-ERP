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
    public partial class FrmInwardOutwardHistory : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmInwardOutwardHistory()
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
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a where 1=1", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                GrdInv.Cols = 12;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //int licolwidth = 0;
                dtM = Bl.SelectInOutDelRpt(TxtLocationCode.Text, "", "", "", "", CmbType.Text);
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
                    if (CmbType.Text == "Outward")
                    {
                        GrdInv[0, 0] = "Location Code";
                        GrdInv[0, 1] = "Location Name";
                        GrdInv[0, 2] = "OutWard No";
                        GrdInv[0, 3] = "OutWard Date";
                        GrdInv[0, 4] = "Type";
                        GrdInv[0, 5] = "Trans No";
                        GrdInv[0, 6] = "Trans Date";
                        GrdInv[0, 7] = "Vendor Code";
                        GrdInv[0, 8] = "Vendor Name";
                        GrdInv[0, 9] = "Outward Quantity";
                        GrdInv[0, 10] = "Deleted By";
                        GrdInv[0, 11] = "Deleted Date";

                    }
                    else if (CmbType.Text == "Inward")
                    {
                        GrdInv[0, 0] = "Location Code";
                        GrdInv[0, 1] = "Location Name";
                        GrdInv[0, 2] = "OutWard No";
                        GrdInv[0, 3] = "OutWard Date";
                        GrdInv[0, 4] = "Type";
                        GrdInv[0, 5] = "Vendor Code";
                        GrdInv[0, 6] = "Vendor Name";
                        GrdInv[0, 7] = "Item Code";
                        GrdInv[0, 8] = "Item Name";
                        GrdInv[0, 9] = "Inward Quantity";
                        GrdInv[0, 10] = "Deleted By";
                        GrdInv[0, 11] = "Deleted Date";
                    }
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

                    if (CmbType.Text == "Outward")
                    {
                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["LocationCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 1] = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", dtM.Rows[i]["LocationCode"].ToString());
                            GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["OutwardNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["Type"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["TransNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 6] = Convert.ToDateTime(dtM.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["Code"].ToString();
                            GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["Name"].ToString();
                            GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["OutwardQty"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["Deletedby"].ToString();
                            GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["DeletedDate"].ToString();
                            j++;
                        }
                    }
                    else if (CmbType.Text == "Inward")
                    {
                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["LocationCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 1] = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", dtM.Rows[i]["LocationCode"].ToString());
                            GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["inwardNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["inwardDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["VendorType"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["VendorCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["VendorName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["Itemcode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 8] = SW.SWGet_Name("ItemName", "Viwitemalldetails", "ItemCode", dtM.Rows[i]["Itemcode"].ToString());
                            GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["InwardQty"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["Deletedby"].ToString();
                            GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["DeletedDate"].ToString();
                            j++;
                        }
                    }
                     //GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                     //GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.CadetBlue);
                     //GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.Black);
                   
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
                LoadReport1();
            }
            else
            {
                MessageBox.Show("Type Should Not Empty");
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutHist");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutHist");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InOutHist");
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
           
        }

        private void TxtInvoiceNo_Leave(object sender, EventArgs e)
        {
          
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
        
        }

        private void TxtStockInward_Leave(object sender, EventArgs e)
        {
        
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
         
        }

        private void TxtProdCode_Leave(object sender, EventArgs e)
        {
      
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
