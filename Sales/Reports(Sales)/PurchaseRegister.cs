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
    public partial class PurchaseRegister : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public PurchaseRegister()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
           SW.SWRowHeaderNoComp(GrdInv);
           //GrdInv.RowCount = 2;

           TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        if (TxtProdCode.Text == "")
                        {
                            SW.SWComSearch("select distinct a.PartyCode,a.PartyName From ViwPurchaseRegister a Where 1=1 and a.partytype='" + CmbInvType.Text + "' and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Location", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.PartyCode,a.PartyName From ViwPurchaseRegister a Where 1=1 and a.partytype='" + CmbInvType.Text + "' and a.MaterialType='" + TxtProdCode.Text + "' and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Location", "a.PartyCode", "a.PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Customer":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and  Productcode='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo  and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and a.invoiceno='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from Tbl_InvoiceHd a,Tbl_CustomerHt b ,tbl_invoicedt c where a.CustomerCode=b.CustomerCode and a.InvoiceNo=c.InvoiceNo and Productcode='" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and InvoiceType='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "Invoice":
                      
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a,tbl_invoicedt b where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and LocationCode= '" + TxtLocationCode.Text + "' and ProductCode= '" + TxtProdCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct InvoiceNo,InvoiceDate  from Tbl_InvoiceHd where InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.InvoiceNo,InvoiceDate  from Tbl_InvoiceHd a, Tbl_invoiceDt b where a.invoiceno =b.invoiceno and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and ProductCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Invoice", "InvoiceNo", "Invoice No", this, "where", "InvoiceDate", "Invoice Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        break;

                    case "Product":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            //if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "'and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and  InvoiceType='" + CmbInvType.Text + "' and a.invoiceNo= '" + TxtInvoiceNo.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct b.ProductCode,c.ItemName  from Tbl_InvoiceHd a,Tbl_InvoiceDt b,tbl_itemhd c where a.InvoiceNo = b.InvoiceNo and b.ProductCode =c.ItemCode and InvoiceType='" + CmbInvType.Text + "' and a.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and CustomerCode= '" + TxtCustCode.Text + "' and a.InvoiceNo= '" + TxtInvoiceNo.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and LocationCode= '" + TxtLocationCode.Text + "'", "Product", "b.ProductCode", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            if (TxtLocationCode.Text == "")
                            {
                                SW.SWComSearch("select distinct A.MaterialType  From ViwPurchaseRegister a Where 1=1 and a.partytype='" + CmbInvType.Text + "' and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ", "Product", "A.MaterialType", "", this, "where", "Material Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct A.MaterialType  From ViwPurchaseRegister a Where 1=1 and a.partytype='" + CmbInvType.Text + "' and  a.PartyCode= '" + TxtLocationCode.Text + "' and a.VoucherDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ", "Product", "A.MaterialType", "", this, "where", "Material Type", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        //TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Party Type Should not be Empty", SW.strCompanyName);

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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbInvType.Text != "")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                        FrmV.Show(this); 
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Party Type Should not be Empty", SW.strCompanyName);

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
                if (CmbInvType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Party Type Should not be Empty",SW.strCompanyName);

                }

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
                if (CmbInvType.Text != "")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                if (CmbInvType.Text != "")
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                    if (CmbInvType.Text != "")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
            SW.SWCntrlsClear(this);
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;
            TxtFrom.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }
        public void LoadReport()
        {
            try
            {
                GrdInv.Cols = 40;
                GrdInv.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                //if (TxtLocationCode.Text == "" && CmbInvType.Text == "")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "FirstLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}

                //else if (TxtLocationCode.Text == "" && CmbInvType.Text != "")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "SecondLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}
                //else if (TxtLocationCode.Text != "" && CmbInvType.Text != "")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "ThirdLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}
                //if (TxtLocationCode.Text == "" && CmbInvType.Text == ""&& comboBox1.Text!="")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, comboBox1.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "ForthLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}

                //else if (TxtLocationCode.Text == "" && CmbInvType.Text != ""&& comboBox1.Text!="")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, comboBox1.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "FifthLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}
                //else if (TxtLocationCode.Text != "" && CmbInvType.Text != "" && comboBox1.Text != "")
                //{
                //    dt = Bl.PurchaseRegister(TxtLocationCode.Text, comboBox1.Text, CmbInvType.Text, TxtInvoiceNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtProdCode.Text, "SixthLevel");
                //    //  dtL1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "SecondLevel");
                //}


                dt = Bl.PurchaseRegister("", CmbInvType.Text, comboBox1.Text, TxtProdCode.Text.Trim(), Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtLocationCode.Text, "FirstLevel");

                 if (dt.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "SL No";
                    GrdInv[0, 1] = "Location Code";
                    GrdInv[0, 2] = "Location Name";
                    GrdInv[0, 3] = "Invoice Type";
                    GrdInv[0, 4] = "Bill Type";
                    GrdInv[0, 5] = "Material Type";
                    GrdInv[0, 6] = "Voucher No";
                    GrdInv[0, 7] = "Voucher Date";

                    GrdInv[0, 8] = "Invoice No";
                    GrdInv[0, 9] = "Invoice Date";
                    GrdInv[0, 10] = "Party Code";
                    GrdInv[0, 11] = "Party Name";
                    GrdInv[0, 12] = "TinNo";
                    GrdInv[0, 13] = "CstNo";
                    GrdInv[0, 14] = "EccNo";
                    GrdInv[0, 15] = "Qty";

                    GrdInv[0, 16] = "Product Total";
                    GrdInv[0, 17] = "Labour Charges";
                    GrdInv[0, 18] = "Assessable Value";
                    GrdInv[0, 19] = "Packing Forward Charges";
                    GrdInv[0, 20] = "Rate of Excise Duty";
                    GrdInv[0, 21] = "Excise Duty";
                    GrdInv[0, 22] = "Edu.Cess @2%";
                    GrdInv[0, 23] = "H. Edu.Cess @1%";
                    GrdInv[0, 24] = "CVD Amount";
                    GrdInv[0, 25] = "CVD Cess Amount";
                    GrdInv[0, 26] = "CVD SHCess Amount";
                    GrdInv[0, 27] = "Custom Duty Amount";
                    GrdInv[0, 28] = "Custom Duty Cess Amount";
                    GrdInv[0, 29] = "Custom Duty SHCess Amount";
                    GrdInv[0, 30] = "Additional Duty";
                    GrdInv[0, 31] = "Rate of Sales Tax";
                    GrdInv[0, 32] = "VAT";
                    GrdInv[0, 33] = "CST";
                    GrdInv[0, 34] = "Freight";
                    GrdInv[0, 35] = "TDS Amount";
                    GrdInv[0, 36] = "Others";
                    GrdInv[0, 37] = "Net Total";
                    GrdInv[0, 38] = "RoundOff Value";
                    GrdInv[0, 39] = "Round Amount";


                    //GrdInv.OutlineCol = 0;
                    //GrdInv.set_ColWidth(0, 250);
                    //*** Level One ***//
                    int j = 0;
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        //GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        //GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = (i + 1).ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 2] = dt.Rows[i]["LocationName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = dt.Rows[i]["InvoiceType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 4] = dt.Rows[i]["PurchaseBillType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dt.Rows[i]["MaterialType"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["VoucherNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 8] = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 9] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 10] = dt.Rows[i]["PartyCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 11] = dt.Rows[i]["PartyName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 12] = dt.Rows[i]["TinNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 13] = dt.Rows[i]["CstNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 14] = dt.Rows[i]["EccNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 15] = dt.Rows[i]["Qty"].ToString();
                        GrdInv[GrdInv.Rows - 1, 16] = dt.Rows[i]["ProductTotal"].ToString();
                        GrdInv[GrdInv.Rows - 1, 17] = dt.Rows[i]["LabourCharges"].ToString();
                        GrdInv[GrdInv.Rows - 1, 18] = dt.Rows[i]["AssValue"].ToString();
                        GrdInv[GrdInv.Rows - 1, 19] = dt.Rows[i]["PackingForwardingAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 20] = dt.Rows[i]["EDPer"].ToString();
                        GrdInv[GrdInv.Rows - 1, 21] = dt.Rows[i]["EDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 22] = dt.Rows[i]["CessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 23] = dt.Rows[i]["ShCessAmount"].ToString();

                        GrdInv[GrdInv.Rows - 1, 24] = dt.Rows[i]["CVDAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 25] = dt.Rows[i]["CVDCessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 26] = dt.Rows[i]["CVDShCessAmount"].ToString();

                        GrdInv[GrdInv.Rows - 1, 27] = dt.Rows[i]["CusDutyAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 28] = dt.Rows[i]["CusCessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 29] = dt.Rows[i]["CusShCessAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 30] = dt.Rows[i]["AdditionalDuty"].ToString();

                        GrdInv[GrdInv.Rows - 1, 31] = dt.Rows[i]["RateOfTax"].ToString();
                        GrdInv[GrdInv.Rows - 1, 32] = dt.Rows[i]["VATAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 33] = dt.Rows[i]["CSTAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 34] = dt.Rows[i]["Freight"].ToString();
                        GrdInv[GrdInv.Rows - 1, 35] = dt.Rows[i]["TdsAmount"].ToString();
                        GrdInv[GrdInv.Rows - 1, 36] = dt.Rows[i]["Others"].ToString();
                        GrdInv[GrdInv.Rows - 1, 37] = dt.Rows[i]["TotalAmount"].ToString();
                        if (Convert.ToString(dt.Rows[i]["RoundOffType"]) != "")
                        {
                            GrdInv[GrdInv.Rows - 1, 38] = Convert.ToDouble(dt.Rows[i]["RoundOffType"].ToString() + dt.Rows[i]["RoundValue"].ToString());
                        }
                        else
                        {
                            GrdInv[GrdInv.Rows - 1, 38] = 0;
                        }
                        GrdInv[GrdInv.Rows - 1, 39] = dt.Rows[i]["RoundAmount"].ToString();
                      
                      
                    }
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                LoadReport();
                //int j = 0;
                //_flex.SetDataBinding(null, string.Empty);
                //ds.Clear();
                //_flex.Rows.Count = 1;
                //DataTable dt1 = new DataTable();
                //dt1 = Bl.SelectInvoiceRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text , TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text);
                //if (dt1.Rows.Count > 0)
                //    {
                //     // GrdInv.DataSource = dt1;

                for (int k = 15; k < GrdInv.Cols; k++)
                {
                    GrdInv.Subtotal(AggregateEnum.Sum, 2, -1, k, "Grand Total");
                }
                GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //    }

                GrdInv.AutoSizeCol(1, 50);
                GrdInv.AutoSizeCol(3, 16);
                SW.SWRowHeaderNoComp(_flex);
                GrdInv.AutoSizeCols();
                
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
                MessageBox.Show("Date Should be with The current Accounting year",SW.strCompanyName);
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");

            if (Convert.ToDateTime(dateTimePicker2.Text)> SW.SWDateNow())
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                    if(TxtLocationCode.Text !="")
                    {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceRpt");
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
                //if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                    FrmV.Show(this);
                }
                //else
                //{
                //    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                //}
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
                    //if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    //else
                    //{
                    //    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    //}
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
                    //if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    //else
                    //{
                    //    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    //}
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
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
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

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbInvType.Text == "Supplier")
            {
                label5.Visible = true;
                label5.Text = "Material :";
                TxtProdCode.Visible = true;
                TxtProdCode.Clear();
            }
            else
            {
                label5.Visible = false;
                TxtProdCode.Visible = false;
                label5.Text = "Product Code :";
                TxtProdCode.Clear();
            }
        }
    }
}
