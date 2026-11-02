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
    public partial class EnquiryQuotPending : Form        
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public EnquiryQuotPending()
        {
            InitializeComponent();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
                FrmV.Show(this);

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
                    FrmV.Show(this);
                    e.Handled = true;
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
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from ViwEnqQuotPnd a,Tbl_Location  b where a.LocationCode =b.LocationCode and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from ViwEnqQuotPnd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and a.Type='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from ViwEnqQuotPnd a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and  PartNo='" + TxtProdCode.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.Type='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from ViwEnqQuotPnd a,Tbl_CustomerHt b  where a.CustomerCode=b.CustomerCode  and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "' and a.EnquiryNo='" + TxtInvoiceNo.Text + "' and a.LocationCode= '" + TxtLocationCode.Text + "' and a.Type='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.CustomerCode,CustomerName  from ViwEnqQuotPnd a,Tbl_CustomerHt b  where a.CustomerCode=b.CustomerCode and PartNo='" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.LocationCode= '" + TxtLocationCode.Text + "' and a.Type='" + CmbInvType.Text + "'", "Customer", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "Enquiry":

                        if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            SW.SWComSearch("select distinct EnquiryNo,EnquiryDate  from ViwEnqQuotPnd where Type='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and LocationCode= '" + TxtLocationCode.Text + "' and PartNo= '" + TxtProdCode.Text + "' and EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Enquiry", "EnquiryNo", "Enquiry No", this, "where", "EnquiryDate", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            SW.SWComSearch("select distinct EnquiryNo,EnquiryDate  from ViwEnqQuotPnd where Type='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Enquiry", "EnquiryNo", "Enquiry No", this, "where", "EnquiryDate", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            SW.SWComSearch("select distinct EnquiryNo,EnquiryDate  from ViwEnqQuotPnd where Type='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "' and EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Enquiry", "EnquiryNo", "Enquiry No", this, "where", "EnquiryDate", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            SW.SWComSearch("select distinct EnquiryNo,EnquiryDate  from ViwEnqQuotPnd  where Type='" + CmbInvType.Text + "' and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and PartNo= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Enquiry", "EnquiryNo", "Enquiry No", this, "where", "EnquiryDate", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;

                    case "Product":
                        if (TxtFrom.Text != "" && TxtTo.Text != "")
                        {
                            if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.PartNo,c.ItemName  from ViwEnqQuotPnd a,tbl_itemhd c where a.PartNo =c.ItemCode and Type='" + CmbInvType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.PartNo", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.PartNo,c.ItemName  from ViwEnqQuotPnd a,tbl_itemhd c where  a.PartNo =c.ItemCode and Type='" + CmbInvType.Text + "' and CustomerCode= '" + TxtCustCode.Text + "'and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.PartNo", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text == "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.PartNo,c.ItemName  from ViwEnqQuotPnd a,tbl_itemhd c where  a.PartNo =c.ItemCode and Type='" + CmbInvType.Text + "' and a.EnquiryNo= '" + TxtInvoiceNo.Text + "' and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.PartNo", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtCustCode.Text != "" && TxtInvoiceNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            {
                                SW.SWComSearch("select distinct a.PartNo,c.ItemName  from ViwEnqQuotPnd a,tbl_itemhd c where  a.PartNo =c.ItemCode and Type='" + CmbInvType.Text + "' and a.EnquiryDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and CustomerCode= '" + TxtCustCode.Text + "' and a.EnquiryNo= '" + TxtInvoiceNo.Text + "' and accyear ='" + MdlAuto.StrAccYear + "' and LocationCode= '" + TxtLocationCode.Text + "'", "Product", "a.PartNo", "c.ItemName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        CmbInvType.Text = "Manufacturing";
                        break;

                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Product":
                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        break;

                    case "Enquiry":
                        TxtInvoiceNo.Text = FrmView.listvar;
                        break;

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
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        Callsearch("Enquiry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        Callsearch("Enquiry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EnqQuotpnd");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdInv.Cols = 14;
            GrdInv.Rows = 1;
        }

        public void LoadReport()
        {
            try
            {
                GrdInv.Cols = 10;
                GrdInv.Rows = 1;
                DataTable dt = new DataTable();                
                int licolwidth = 0;
                dt = Bl.SelectEnqQuotPndRpt(TxtLocationCode.Text, TxtCustCode.Text, CmbInvType.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, TxtAccYear.Text);

                if (dt.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "Enquiry No";
                    GrdInv[0, 1] = "Enquiry Date";
                    GrdInv[0, 2] = "Account Year";
                    GrdInv[0, 3] = "Customer Name";
                    GrdInv[0, 4] = "Location Code";
                    GrdInv[0, 5] = "Type";
                    GrdInv[0, 6] = "Part No";
                    GrdInv[0, 7] = "Part Name";
                    GrdInv[0, 8] = "Pending Quantity";
                    GrdInv[0, 9] = "Uom";


                    GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 250);
                    //*** Level One ***//                    
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv.set_IsSubtotal(GrdInv.Rows - 1, true);
                        GrdInv.set_RowOutlineLevel(GrdInv.Rows - 1, 0);
                        GrdInv[GrdInv.Rows - 1, 0] = dt.Rows[i]["EnquiryNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dt.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dt.Rows[i]["AccYear"].ToString();
                        GrdInv[GrdInv.Rows - 1, 3] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[i]["CustomerCode"].ToString());
                        GrdInv[GrdInv.Rows - 1, 4] = dt.Rows[i]["LocationCode"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dt.Rows[i]["Type"].ToString();
                        GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["PartNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 7] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        GrdInv[GrdInv.Rows - 1, 8] = dt.Rows[i]["PendingQuantity"];
                        GrdInv[GrdInv.Rows - 1, 9] = dt.Rows[i]["Uom"].ToString();
                    }
                    for (int i = 0; i < GrdInv.Cols; i++)
                    {
                        if (i != 3)
                        {
                            licolwidth = licolwidth + GrdInv.get_ColWidth(i);
                        }
                    }

                    GrdInv.set_ColWidth(3, (GrdInv.Width - licolwidth) - 25);

                    for (int i = 1; i < GrdInv.Rows - 1; i++)
                    {
                        if (GrdInv.get_IsSubtotal(i) != true)
                        {
                            GrdInv.set_IsCollapsed(i, true);
                        }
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
                GrdInv.AutoSizeCol(1, 50);
                GrdInv.AutoSizeCol(3, 15);
                SW.SWRowHeaderNoComp(_flex);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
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
