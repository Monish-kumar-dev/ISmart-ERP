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
    public partial class FrmSalesReturnReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmSalesReturnReport()
        {
            InitializeComponent();
        }

        private void FrmSalesReturnReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdInv);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbInvType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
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
                    if (CmbInvType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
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
                if (CmbInvType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Invoice Type", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmSalesReturnReport");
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        if (CmbInvType.Text == "Sales Return")
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_SalesReturnHd a,Tbl_Location  b, UserLocation c where a.LocationCode=c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "' and a.LocationCode =b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Customer":
                      
                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b  where a.CustomerCode=b.CustomerCode  and  a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.AccYear ='" + MdlAuto.StrAccYear + "' ", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "' and c.ItemCode='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b  where a.CustomerCode=b.CustomerCode  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SalesReturnNo='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct a.CustomerCode,b.CustomerName  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode='" + TxtProdCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' ", "Customer", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                        
                        break;

                    case "Invoice":
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.CustomerCode= '" + TxtCustCode.Text + "' and  a.LocationCode= '" + TxtLocationCode.Text + "' and c.ItemCode= '" + TxtProdCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a. accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a. LocationCode= '" + TxtLocationCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturnDate", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.CustomerCode= '" + TxtCustCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "a.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct  a.SalesReturnNo,a.SalesReturnDate  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c  where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and c.ItemCode= '" + TxtProdCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "a.SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        break;

                    case "Product":
                            if (TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct  c.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and  a.LocationCode= '" + TxtLocationCode.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct  c.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a. CustomerCode= '" + TxtCustCode.Text + "'and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct c.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a.SalesReturnNo= '" + TxtInvoiceNo.Text + "' and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and a.LocationCode= '" + TxtLocationCode.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                                {
                                    SW.SWComSearch("select distinct c.ItemCode,d.ItemName,d.CustomerPartNo  from Tbl_SalesReturnHd A,ViwAllVendors b,Tbl_SalesReturnDt c,tbl_itemhd d   where a.CustomerCode=b.CustomerCode and a.SalesReturnNo=c.SalesReturnNo and c.ItemCode=d.ItemCode  and a.SalesReturnDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.CustomerCode= '" + TxtCustCode.Text + "' and a.SalesReturnNo= '" + TxtInvoiceNo.Text + "' and a.accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode= '" + TxtLocationCode.Text + "'", "Product", "c.ItemCode", "d.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                }

                            }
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

                        //CmbInvType.Text = "Taxable";
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbInvType.Text != "")
                {
                    if (CmbInvType.Text == "Sales Return")
                    {
                        LoadSalesReturnReport();
                    }
                    else
                    {
                        MessageBox.Show("Choose the Report Type");
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;
            SW.SWRowHeaderNoComp(GrdInv);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        public void LoadSalesReturnReport()
        {
            try
            {
                GrdInv.Cols = 27;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                //int licolwidth = 0;
                dtM = Bl.SalesReturnReport(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SalesReturnDetailed");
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

                    GrdInv[0, 0] = "SalesReturn No";
                    GrdInv[0, 1] = "SalesReturn Date";
                    GrdInv[0, 2] = "Invoice No";
                    GrdInv[0, 3] = "Invoice Date";
                    GrdInv[0, 4] = "Customer Code";
                    GrdInv[0, 5] = "Customer Name";
                    GrdInv[0, 6] = "Po No";
                    GrdInv[0, 7] = "Po Date";
                    GrdInv[0, 8] = "Customer PoNo";
                    GrdInv[0, 9] = "Item Code";
                    GrdInv[0, 10] = "Item Name";
                    GrdInv[0, 11] = "Customer PartNo";
                    GrdInv[0, 12] = "Quantity";
                    GrdInv[0, 13] = "Rate";
                    GrdInv[0, 14] = "Amount";
                    GrdInv[0, 15] = "ED %";
                    GrdInv[0, 16] = "ED Amount";
                    GrdInv[0, 17] = "GST %";
                    GrdInv[0, 18] = "CGST %";
                    GrdInv[0, 19] = "CGST Amount";
                    GrdInv[0, 20] = "SGST %";
                    GrdInv[0, 21] = "SGST Amount";
                    GrdInv[0, 22] = "IGST %";
                    GrdInv[0, 23] = "IGST Amount";
                    GrdInv[0, 24] = "UGST %";
                    GrdInv[0, 25] = "UGST Amount";
                    GrdInv[0, 26] = "Total Amount";
                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 125);
                    GrdInv.set_ColWidth(3, 100);
                    GrdInv.set_ColWidth(4, 100);
                    GrdInv.set_ColWidth(5, 200);
                    GrdInv.set_ColWidth(6, 150);
                    GrdInv.set_ColWidth(7, 100);
                    GrdInv.set_ColWidth(8, 100);
                    GrdInv.set_ColWidth(9, 150);
                    GrdInv.set_ColWidth(10, 200);
                    GrdInv.set_ColWidth(11, 150);
                    GrdInv.set_ColWidth(12, 100);
                    GrdInv.set_ColWidth(13, 100);
                    GrdInv.set_ColWidth(14, 100);
                    GrdInv.set_ColWidth(15, 100);
                    GrdInv.set_ColWidth(16, 100);
                    GrdInv.set_ColWidth(17, 100);
                    GrdInv.set_ColWidth(18, 100);
                    GrdInv.set_ColWidth(19, 100);
                    GrdInv.set_ColWidth(20, 100);
                    GrdInv.set_ColWidth(21, 100);
                    GrdInv.set_ColWidth(22, 100);
                    GrdInv.set_ColWidth(23, 100);
                    GrdInv.set_ColWidth(24, 100);
                    GrdInv.set_ColWidth(25, 100);
                    GrdInv.set_ColWidth(26, 100);
                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["SalesReturnNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = Convert.ToDateTime(dtM.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustomerCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["CustomerName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["PONo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDateTime(dtM.Rows[i]["PODate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["CustomerPONo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["ItemCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["CustomerPartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["ReceivedQty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dtM.Rows[i]["Rate"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dtM.Rows[i]["Amount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dtM.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dtM.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dtM.Rows[i]["GST"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dtM.Rows[i]["CGST"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dtM.Rows[i]["CGstAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dtM.Rows[i]["SGST"].ToString();
                        GrdInv[GrdInv.Rows - 1, 21] = dtM.Rows[i]["SGstAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 22] = dtM.Rows[i]["IGST"].ToString();
                        GrdInv[GrdInv.Rows - 1, 23] = dtM.Rows[i]["IGstAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 24] = dtM.Rows[i]["UGST"].ToString();
                        GrdInv[GrdInv.Rows - 1, 25] = dtM.Rows[i]["UGstAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 26] = Math.Round(Convert.ToDouble(dtM.Rows[i]["NetAmount"].ToString()),0);
                        j++;
                    }
                    GrdInv.Subtotal(AggregateEnum.Clear);
                    for (int c = 12; c < GrdInv.Cols; c++)
                    {
                        if (c != 13 && c != 15 && c != 27 && c != 17  && c != 18 && c != 20 && c != 22 && c != 24)
                        {
                            GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");

                            GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                       }
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
    }
}
