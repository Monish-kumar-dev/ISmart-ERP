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
    public partial class InvoiceCostingReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public InvoiceCostingReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            dt.Rows.Clear();
            c1FlexGridClassic1.Rows = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtInvoiceNo.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            CmbInvType.SelectedIndex = -1;
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGridClassic1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGridClassic1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGridClassic1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd1 a,Tbl_Location  b where a.LocationCode=b.LocationCode and a.accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Customer":
                            string string4 = "select distinct  b.CustomerCode,b.CustomerName from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                            if (TxtLocationCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }

                            if (CmbInvType.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                string4 = string4 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }
                            if (TxtInvoiceNo.Text != "")
                            {
                                string4 = string4 + "and" + " " + "b.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }
                            SW.SWComSearch(string4, "Customer", "b.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    case "Product":
                            string STR3 = "select distinct a.PartCode,c.ItemName,c.CustomerPartNo from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                            if (TxtLocationCode.Text != "")
                            {
                                STR3 = STR3 + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }

                            if (CmbInvType.Text != "")
                            {
                                STR3 = STR3 + "and" + " " + "b.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            }
                            if (TxtCustCode.Text != "")
                            {
                                STR3 = STR3 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtInvoiceNo.Text != "")
                            {
                                STR3 = STR3 + "and" + " " + "b.InvoiceNo=" + "'" + TxtInvoiceNo.Text + "'";
                            }
                            SW.SWComSearch(STR3, "Product", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Desc", "c.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    case "Invoice":
                            
                            string STR5 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";

                            if (TxtLocationCode.Text != "")
                            {
                                STR5 = STR5 + "and" + " " + "b.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }

                            if (CmbInvType.Text != "")
                            {
                                STR5 = STR5 + "and" + " " + "b.InvoiceType=" + "'" + CmbInvType.Text + "'";
                            }
                            if (TxtCustCode.Text != "")
                            {
                                STR5 = STR5 + "and" + " " + "b.CustomerCode=" + "'" + TxtCustCode.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                STR5 = STR5 + "and" + " " + "a.PartCode=" + "'" + TxtProdCode.Text + "'";
                            }
                            SW.SWComSearch(STR5, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "Product":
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
        public void LOADDATAINVOICE()
        {
            Cursor.Current = Cursors.WaitCursor;
            c1FlexGridClassic1.Cols = 1;
            c1FlexGridClassic1.Cols = 29;
            c1FlexGridClassic1.AllowMerging = AllowMergingEnum.Free;
            c1FlexGridClassic1.Rows = 1;
            c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 3;
            c1FlexGridClassic1.FixedRows = 4;

            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = "GST Invoice No.";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = "Invoice Date";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2] = "Invoice Type";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = "Item Code";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] = "Item Name";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = "Customer PartNo";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = "Invoice Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 7] = "Rate / Qty";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 8] = "Customer Name";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 9] = "Sale Value";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 10] = "GST(%)";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 11] = "CGST(%)";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 12] = "CGST Amount";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 13] = "SGST(%) ";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 14] = "SGST Amount";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 15] = "IGST(%)";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 16] = "IGST Amount";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 17] = "UTGST(%)";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 18] = "UTGST Amount";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 19] = "Amorted Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 20] = "Invoice Value";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 21] = "Raw Material Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 22] = "% of Material Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 23] = "Process Cost(Inv. Value - RM Cost)";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 24] = "% Of Process Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 25] = "Transport cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 26] = "Total Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 27] = "% of Total Cost";
            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 28] = "Difference";

            //Header
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, c1FlexGridClassic1.Cols - 1, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, c1FlexGridClassic1.Cols - 1, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 2, 0, 2, c1FlexGridClassic1.Cols - 1, true);
            
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, 0, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, 0, TextAlignEnum.CenterCenter);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 2, 0, 2, 0, TextAlignEnum.CenterCenter);
            
            //Header
            c1FlexGridClassic1.set_MergeCol(0, true);
            c1FlexGridClassic1.set_MergeRow(0, true);
            c1FlexGridClassic1.set_MergeCol(1, true);
            c1FlexGridClassic1.set_MergeRow(1, true);
            c1FlexGridClassic1.set_MergeCol(2, true);
            c1FlexGridClassic1.set_MergeRow(2, true);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, c1FlexGridClassic1.Cols - 1,SW.strCompanyName);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, c1FlexGridClassic1.Cols - 1, "TURNOVER COSTING REPORT");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, c1FlexGridClassic1.Cols - 1, "INVOICE VALUE TO DEDUCTION COST");
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 0, c1FlexGridClassic1.Cols - 1, Color.LightPink);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 0, 1, c1FlexGridClassic1.Cols - 1, Color.LightPink);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 0, 2, c1FlexGridClassic1.Cols - 1, Color.LightPink);

            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 0, 3, c1FlexGridClassic1.Cols - 1, Color.LightGreen);
            c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 3, 0, 3, c1FlexGridClassic1.Cols - 1, true);
            DataTable IC = new DataTable();
            String invoice = "";
            IC = BL.SelectTunOverCostinGReport(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Detailed", "", "", "", "", "");
            if (IC.Rows.Count > 0)
            {
                for (int i = 0; i < IC.Rows.Count; i++)
                {
                    if (i != 0)
                    {
                        if (invoice == IC.Rows[i]["InvoiceNo"].ToString())
                        {
                            c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
                        }
                        else
                        {
                            c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 2;
                        }
                    }
                    else
                    {
                        c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
                    }
   
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = IC.Rows[i]["InvoiceNo"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 1] = Convert.ToDateTime(IC.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2] = IC.Rows[i]["InvoiceType"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = IC.Rows[i]["PartCode"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] = IC.Rows[i]["PartName"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = IC.Rows[i]["CustomerPartNo"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = IC.Rows[i]["Qty"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 7] = IC.Rows[i]["BasicRate"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 8] = IC.Rows[i]["CustomerName"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 9] = IC.Rows[i]["Amount"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 10] = IC.Rows[i]["GstPer"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 11] = IC.Rows[i]["EDPer"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 12] = IC.Rows[i]["EDAmt"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 13] = IC.Rows[i]["TaxPer"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 14] = IC.Rows[i]["TaxAmt"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 15] = IC.Rows[i]["SerTaxPer"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 16] = IC.Rows[i]["SerTaxAmt"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 17] = IC.Rows[i]["SBcessPer"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 18] = IC.Rows[i]["SBcessAmount"].ToString();
                                                                 
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 19] = IC.Rows[i]["AmorRate"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 20] = IC.Rows[i]["TotalAmount"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 21] = IC.Rows[i]["RMCOSTVALUE"].ToString();
                    String Rmcostval, TotalCostv = ""; Double RmcostvalD = 0; String SalesValue = ""; Double SalesValueD = 0; Double RmCostPer, TotalCostD, TotalCostT = 0; Double RmCostPerP = 0; String PCOST = ""; Double PCD = 0; Double PROCESCOSTPER = 0;
                    Rmcostval = IC.Rows[i]["RMCOSTVALUE"].ToString();
                    SalesValue = IC.Rows[i]["Amount"].ToString();
                    PCOST = IC.Rows[i]["ProcessCost"].ToString();
                    if (!String.IsNullOrEmpty(Rmcostval))
                    {
                        RmcostvalD = Convert.ToDouble(Rmcostval);
                    }
                    else
                    {
                        RmcostvalD = 0;
                    }
                    if (!String.IsNullOrEmpty(SalesValue))
                    {
                        SalesValueD = Convert.ToDouble(SalesValue);
                    }
                    else
                    {
                        SalesValueD = 0;
                    }
                    if (!String.IsNullOrEmpty(PCOST))
                    {
                        PCD = Convert.ToDouble(PCOST);
                    }
                    else
                    {
                        PCD = 0;
                    }
                    RmCostPer = (RmcostvalD / SalesValueD) * 100;
                    PROCESCOSTPER = (PCD / SalesValueD) * 100;
                    TotalCostv = (RmcostvalD + PCD).ToString("F2");
                    if (!String.IsNullOrEmpty(TotalCostv))
                    {
                        TotalCostD = Convert.ToDouble(TotalCostv);
                    }
                    else
                    {
                        TotalCostD = 0;
                    }
                    TotalCostT = (TotalCostD / SalesValueD) * 100;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 22] = RmCostPer.ToString("F2") + "%";
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 23] = IC.Rows[i]["ProcessCost"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 24] = PROCESCOSTPER.ToString("F2") + "%";
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 25] = IC.Rows[i]["FreightAmt"].ToString();
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 26] = TotalCostD;
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 27] = TotalCostT.ToString("F2") + "%";
                    c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 28] = (SalesValueD - TotalCostD).ToString("F2"); 

                }
                c1FlexGridClassic1.AutoSizeCols();
                c1FlexGridClassic1.AllowSorting = AllowSortingEnum.None;
            }
        }

        private void InvoiceCostingReport_FormClosing(object sender, FormClosingEventArgs e)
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LOADDATAINVOICE();
        }

        private void InvoiceCostingReport_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

     
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
                FrmV.Show(this);
               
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
               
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
                        FrmV.Show(this);
                        e.Handled = true;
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

         

        
        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TurnOverCostingReport");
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


    }
}
