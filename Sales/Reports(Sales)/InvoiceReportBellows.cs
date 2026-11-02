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
    public partial class InvoiceReportBellows : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public InvoiceReportBellows()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void InvoiceReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(FlexProcess);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("InvoiceReportCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Customer":
                        SW.SWComSearch("InvoiceReportCallsearch", "CUSTOMER", "Customer", TxtInvoiceNo.Text, DPFROm.Text, DtpTo.Text, "", "", "", "", "", "");
                        break;
                    case "Invoice":
                        SW.SWComSearch("InvoiceReportCallsearch", "INVOICE", "Invoice", TxtCustCode.Text, DPFROm.Text, DtpTo.Text, "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Invoice":
                        TxtInvoiceNo.Text = FrmViewNew.listvar;
                        break;

                  
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

            FlexProcess.DataSource = null;
            FlexProcess.Rows = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtInvoiceNo.Clear();
            TxtDays.Clear();
         
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click_1(object sender, EventArgs e)
        {
            PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtDays_Leave(object sender, EventArgs e)
        {
            if (TxtDays.Text != "")
            {
                int totalCount = int.Parse(TxtDays.Text) - 1;
                DateTime dt = DateTime.Now;
                dt = dt.AddDays(-totalCount);
                DPFROm.Text = Convert.ToString(dt);
                LoadReport2();
            }
        }

        private void TxtDays_Validated(object sender, EventArgs e)
        {
            if (TxtDays.Text != "")
            {
                int totalCount = int.Parse(TxtDays.Text) - 1;
                DateTime dt = DateTime.Now;
                dt = dt.AddDays(-totalCount);
                DPFROm.Text = Convert.ToString(dt);
                LoadReport2();
            }
            
        }

        private void TxtDays_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtDays.Text, e);
            int ascii = Convert.ToInt16(e.KeyChar);
            if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                  
                        Callsearch("Location");
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Customer");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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
                         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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
                        Callsearch("Invoice");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InvoiceRptBellows");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport2();
        }

        public void LoadReport2()
        {
            try
            {
                FlexProcess.DataSource = null;
                FlexProcess.Rows = 1;
                FlexProcess.Cols = 8;
                FlexProcess.FixedRows = 1;
                FlexProcess.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceDetailedRptBellows(TxtLocationCode.Text, TxtCustCode.Text, "", TxtInvoiceNo.Text, DPFROm.Text, DtpTo.Text, "", "Detailed", "", "", "", "", "");
                if (dtM.Rows.Count > 0)
                {
                    FlexProcess.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, FlexProcess.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    FlexProcess.AllowMerging = AllowMergingEnum.RestrictCols;
                    FlexProcess.AllowDragging = AllowDraggingEnum.Both;
                    FlexProcess.AllowFreezing = AllowFreezingEnum.Both;
                    FlexProcess[0, 0] = "Customer Code";
                    FlexProcess[0, 1] = "Customer Name";
                    FlexProcess[0, 2] = "Invoice No";
                    FlexProcess[0, 3] = "Invoice Date";
                    FlexProcess[0, 4] = "Item Code";
                    FlexProcess[0, 5] = "Item Name";
                    FlexProcess[0, 6] = "Qty";
                    FlexProcess[0, 7] = "Amount";
                    FlexProcess.set_ColWidth(0, 200);
                    FlexProcess.set_ColWidth(1, 100);
                    FlexProcess.set_ColWidth(2, 150);
                    FlexProcess.set_ColWidth(3, 200);
                    FlexProcess.set_ColWidth(4, 150);
                    FlexProcess.set_ColWidth(5, 150);
                    FlexProcess.set_ColWidth(6, 150);
                    FlexProcess.set_ColWidth(7, 100);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        FlexProcess.Rows = FlexProcess.Rows + 1;
                        FlexProcess[FlexProcess.Rows - 1, 2] = dtM.Rows[i]["InvoiceNo"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        FlexProcess[FlexProcess.Rows - 1, 0] = dtM.Rows[i]["CustomerCode"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 1] = dtM.Rows[i]["CustomerName"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 4] = dtM.Rows[i]["PartCode"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 5] = dtM.Rows[i]["PartName"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 6] = dtM.Rows[i]["Qty"].ToString();
                        FlexProcess[FlexProcess.Rows - 1, 7] = dtM.Rows[i]["Amount"].ToString();

                        j++;
                    }
                    FlexProcess.Subtotal(AggregateEnum.Clear);
                    for (int c = 6; c < 8; c++)
                    {
                        FlexProcess.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                        FlexProcess.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
       
    }
}
