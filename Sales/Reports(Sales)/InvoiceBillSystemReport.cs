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
    public partial class InvoiceBillSystemReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public InvoiceBillSystemReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void InvoiceReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdInv);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            CmbType.SelectedIndex = 0;
            //lblsaretno.Visible = false;
            label3.Visible = true;
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //GrdInv.RowCount = 2;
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

                  
                    //case "Invoice":
                                               
                    //        string string1 = "select distinct  b.InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                          
                    //        SW.SWComSearch(string1, "Invoice", "b.InvoiceNo", "b.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    //    break;

                    case "Invoice":

                        if (TxtCustCode.Text == "")
                        {
                            //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                            string string1 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceBillReportRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'";
                            SW.SWComSearch(string1, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string string1 = "select distinct  InvoiceNo,InvoiceDate from ViwInvoiceBillReportRpt  where    Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "'and  customercode= '" + TxtCustCode.Text + "'";
                            SW.SWComSearch(string1, "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Customer":

                        //  string string1 = "select distinct  substring(b.invoiceno,11,5) as InvoiceNo,b.InvoiceDate from Tbl_InvoiceDt1 A,Tbl_InvoiceHd1 b,Tbl_ItemHd  c,Tbl_ItemSubGroup d,Tbl_Location e  where A.InvoiceNo=b.InvoiceNo and A.PartCode=c.ItemCode and c.subgroup=d.SubGroupCode  and c.MainGroup=d.MainGroupCode and b.LocationCode=e.LocationCode  and  b.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  b.LocationCode= '" + TxtLocationCode.Text + "' and b.accyear ='" + MdlAuto.StrAccYear + "'";
                        string string4 = "select distinct  a.CustomerCode,b.customername from ViwInvoiceBillReportRpt as a,tbl_customerht as b   where  a.customercode=b.customercode and  a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "'";
                        SW.SWComSearch(string4, "Customer", "a.CustomerCode", "b.customername", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbTally.Checked == false)
                    {
                        //if (CmbInvType.Text == "")
                        //{
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
                            FrmV.Show(this);
                            e.Handled = true;
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                        //}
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
                if (CmbTally.Checked == false)
                {
                    //if (CmbInvType.Text == "")
                    //{
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("Location");
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (CmbInvType.Text != "")
                //{
                    Callsearch("Location");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
                    FrmV.Show(this);
                //}
                //else
                //{
                //    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Customer");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void txtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
           // SW.SWCntrlsClear(this);
            GrdInv.DataSource = null;
           // DtTally.Rows.Clear();
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;

            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtContractType.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtCatCode.Clear();
            TxtCatName.Clear();
            TxtSalesType.Clear();
            TxtInvoiceNo.Text = "";
            TxtSalesType.Text = "";
            TxtContractType.Text = "";
            TxtCatCode.Text = "";
            TxtCatName.Text = "";


            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            //lblsaretno.Visible = false;
            label3.Visible = true;
            CmbTally.Checked = false;
            if (CmbTally.Checked == false)
            {
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label5.Visible = true;
            }
            else
            {
                TxtProdCode.Visible = false;
                TxtProdName.Visible = false;
                label5.Visible = false;
            }
        }

     
        private void BtnProcess_Click(object sender, EventArgs e)
 
        {
            try
            {
                LoadReport();
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
       
        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Invoice");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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
        public void LoadReport()
        {
            try
            {
                GrdInv.DataSource = null;
                GrdInv.Rows = 1;
                GrdInv.Cols = 18;
                GrdInv.FixedRows = 1;
                //GrdInv.FixedCols = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dtM = Bl.SelectInvoiceBillSystem(TxtLocationCode.Text, TxtCustCode.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, "Detailed");
                if (dtM.Rows.Count > 0)
                {
                    //GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;
                   // GrdInv.DataSource = dtM;

                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_MergeRow(0, true);
                    GrdInv.set_MergeCol(GrdInv.Cols - 1, true);
                    GrdInv.set_RowHeight(0, 50);
                    GrdInv.WordWrap = true;

                    GrdInv[0, 1] = "From Place";
                    GrdInv[0, 2] = "Full Address";
                    GrdInv[0, 3] = "Document No/Invoice No";
                    GrdInv[0, 4] = "Document Date";
                    GrdInv[0, 5] = "GST Dealer's TIN";
                    GrdInv[0, 6] = "Pincode";
                    GrdInv[0, 7] = "State Name";
                    GrdInv[0, 8] = "Description";
                    GrdInv[0, 9] = "HSN Code";
                    GrdInv[0, 10] = "Quantity";
                    GrdInv[0, 11] = "Value/Taxable Value (Rs.)";
                    GrdInv[0, 12] = "GST Values";
                    GrdInv[0, 13] = "Total Invoice Value";
                    GrdInv[0, 14] = "Transporter ID / NAME";
                    GrdInv[0, 15] = "Transporter Doc. No. & Date";
                    GrdInv[0, 16] = "Approximate Distance (in KM)";
                    GrdInv[0, 17] = "Vehicle No";
                   

                    //GrdInv.set_ColWidth(1, 200);
                    GrdInv.set_ColWidth(2, 500);
                    //GrdInv.set_ColWidth(3, 200);
                    //GrdInv.set_ColWidth(4, 200);
                    //GrdInv.set_ColWidth(5, 150);
                    //GrdInv.set_ColWidth(6, 150);
                    //GrdInv.set_ColWidth(7, 100);
                    //GrdInv.set_ColWidth(8, 100);
                    //GrdInv.set_ColWidth(9, 100);
                    //GrdInv.set_ColWidth(10, 100);
                    //GrdInv.set_ColWidth(11, 100);
                    //GrdInv.set_ColWidth(12, 100);
                    //GrdInv.set_ColWidth(13, 150);
                    //GrdInv.set_ColWidth(14, 100);
                    //GrdInv.set_ColWidth(15, 150);
                    //GrdInv.set_ColWidth(16, 100);
                    //GrdInv.set_ColWidth(17, 00);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {

                         
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 1] = dtM.Rows[i]["FromPlace"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] =MdlAuto.CompanyName +" " +SW.ini_address1 +" "+SW.ini_address2;
                        GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd-MM-yyyy");
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["GstInNo"].ToString();

                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PinCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["statename"].ToString();
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["Description"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["HsnCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["InvoiceQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["InvoiceValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["GSTValue"].ToString();

                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["TotalValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["TransporterIDNAME"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["TransporterNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["ApproximateDistance"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["VehicleNo"].ToString();
                     

                        j++;
                    }
                    //GrdInv.Subtotal(AggregateEnum.Clear);
                    //for (int c = 10; c < 13; c++)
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
       
        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Location");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void InvoiceReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                   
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

        private void InvoiceReport_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbInvType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbInvType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtInvoiceNo.Clear();
            CmbInvType.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            GrdInv.Rows = 1;
        }

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

            if (CmbInvType.Text == "Export Invoice")
            {
                label5.Visible = false;
                TxtProdCode.Visible = false;
                TxtProdName.Visible = false;
                label8.Visible=false;
                    TxtCatCode.Visible=false;
                    TxtCatName.Visible=false;

                        label9.Visible=false;
                        TxtSalesType.Visible=false;
                        label10.Visible = false;
                            TxtContractType.Visible=false;
            }
            else
            {
                label5.Visible = true;
                TxtProdCode.Visible = true;
                TxtProdName.Visible = true;
                label8.Visible = true;
                TxtCatCode.Visible = true;
                TxtCatName.Visible = true;

                label9.Visible = true;
                TxtSalesType.Visible = true;
                label10.Visible = true;
                TxtContractType.Visible = true;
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

        private void CmbTally_CheckedChanged(object sender, EventArgs e)
        {
            //if (CmbTally.Checked == false)
            //{
            //    DtTally.Rows.Clear();
            //    TxtProdCode.Visible = true;
            //    TxtProdName.Visible = true;
            //    label5.Visible = true;
            //    CmbInvType.SelectedIndex = -1;
            //    GrdInv.Rows = 1;
            //    TxtLocationCode.Clear();
            //    TxtLocationName.Clear();
            //    TxtContractType.Clear();
            //    TxtCustCode.Clear();
            //    TxtCustName.Clear();
            //    TxtProdCode.Clear();
            //    TxtProdName.Clear();
            //    TxtCatCode.Clear();
            //    TxtCatName.Clear();
            //    TxtSalesType.Clear();
            //    TxtInvoiceNo.Text = "";
            //    TxtSalesType.Text = "";
            //    TxtContractType.Text = "";
            //    TxtCatCode.Text = "";
            //    TxtCatName.Text = "";
            //}
            //else
            //{
            //    DtTally.Rows.Clear();
            //    TxtProdCode.Visible = false;
            //    TxtProdName.Visible = false;
            //    label5.Visible = false;
            //    TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            //    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            //    GrdInv.Rows = 1;
            //    CmbInvType.SelectedIndex = -1;
            //    TxtLocationCode.Clear();
            //    TxtLocationName.Clear();
            //    TxtContractType.Clear();
            //    TxtCustCode.Clear();
            //    TxtCustName.Clear();
            //    TxtProdCode.Clear();
            //    TxtProdName.Clear();
            //    TxtCatCode.Clear();
            //    TxtCatName.Clear();
            //    TxtSalesType.Clear();
            //    TxtInvoiceNo.Text = "";
            //    TxtSalesType.Text = "";
            //    TxtContractType.Text = "";
            //    TxtCatCode.Text = "";
            //    TxtCatName.Text = "";
            //}
        }

        private void TxtCatCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Category");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtCatCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtCatCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Category");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtSalesType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("SalesType");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtSalesType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SalesType");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtSalesType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SalesType");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtContractType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("ContractType");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtContractType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (TxtLocationCode.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ContractType");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void TxtContractType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ContractType");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceBillSystemRpt");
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

        private void GrdInv_Click(object sender, EventArgs e)
        {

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
