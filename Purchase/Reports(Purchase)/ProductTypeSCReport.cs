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
    public partial class ProductTypeSCReport: Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public ProductTypeSCReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void InvoiceReport_Load(object sender, EventArgs e)
        {
          

  
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Subcontractor":
                        
                            string string1 = "select distinct  a.SubContractCode,a.SubContractName from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                            SW.SWComSearch(string1, "Subcontractor", "a.SubContractCode", "a.SubContractName", this, "where", "SubContract Code", "SubContract Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            break;
                        
                    case "Itemcode":
                            if (Cmbtypes.Text == "SubContractor Wise")
                            {
                                if (TxtSubCode.Text != "")
                                {
                                    string string2 = "select distinct  a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo  where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.SubContractCode='" + TxtSubCode.Text + "'";
                                    SW.SWComSearch(string2, "Itemcode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name","Asc", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    string string2 = "select distinct  a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo  where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                                    SW.SWComSearch(string2, "Itemcode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name","Asc", "a.CustomerPartNo", "Customer Part No","", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }

                            else
                            {
                                if (CmbInvType.Text != "")
                                {
                                    string string2 = "select distinct  a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo  where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.ProductType='" + CmbInvType.Text + "'";
                                    SW.SWComSearch(string2, "Itemcode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name","Asc", "a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                                else
                                {
                                    string string2 = "select distinct  a.ItemCode,a.ItemName,a.CustomerPartNo from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo  where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                                    SW.SWComSearch(string2, "Itemcode", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc","a.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                                }
                            }
                        break;

                    case "Operation":
                        if (Cmbtypes.Text == "Product Type Wise")
                        {
                            if (TxtItemCode.Text != "" && CmbInvType.Text != "")
                            {
                                string string3 = "select distinct  a.OperationCode,a.OperationName from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.ProductType='" + CmbInvType.Text + "' and a.ItemCode='" + TxtItemCode.Text + "'";

                                SW.SWComSearch(string3, "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmbInvType.Text != "")
                            {
                                string string3 = "select distinct  a.OperationCode,a.OperationName from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  a.ProductType='" + CmbInvType.Text + "'";

                                SW.SWComSearch(string3, "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtItemCode.Text != "")
                            {
                                string string3 = "select distinct  a.OperationCode,a.OperationName from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and a.ItemCode='" + TxtItemCode.Text + "'";

                                SW.SWComSearch(string3, "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else 
                            {
                                string string3 = "select distinct  a.OperationCode,a.OperationName from Tbl_ProductTypeSubOpMap a join Tbl_InvoiceDt1 b on a.ItemCode=b.PartCode join Tbl_InvoiceHd1 c  on b.InvoiceNo=c.InvoiceNo where c.Invoicedate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)";

                                SW.SWComSearch(string3, "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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


                    case "Subcontractor":
                        TxtSubCode.Text = FrmView.listvar;
                        TxtSubcName.Text = FrmView.ListSubVar;
                        break;
                    case "Itemcode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "Operation":
                        TxtOprecode.Text = FrmView.listvar;
                        TxtOperationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void BtnCancel_Click(object sender, EventArgs e)
        {
        
            GrdSub.DataSource = null;
            //GrdSub.Cols = 14;
            GrdSub.Rows = 1;


            TxtItemCode.Clear();

            TxtItemName.Clear();
            TxtOprecode.Clear();
            TxtSubCode.Clear();
            TxtSubcName.Text = "";
            TxtOperationName.Text = "";
        


         
        }

        public void LoadReport1()
        {
            try
            {
                if (Cmbtypes.Text == "SubContractor Wise")
                {
                    GrdSub.DataSource = null;
                    GrdSub.Rows = 1;
                    GrdSub.Cols = 11;
                    GrdSub.FixedRows = 1;
                    //GrdSub.FixedCols = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectProductRptNew(TxtSubCode.Text, TxtItemCode.Text, TxtOprecode.Text, CmbInvType.Text, TxtFrom.Text, TxtTo.Text, "Detailed");
                    if (dtM.Rows.Count > 0)
                    {
                        GrdSub.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdSub.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdSub.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdSub.AllowDragging = AllowDraggingEnum.Both;
                        GrdSub.AllowFreezing = AllowFreezingEnum.Both;

                        GrdSub[0, 0] = "Item Type";
                        GrdSub[0, 1] = "Operation Code";
                        GrdSub[0, 2] = "Operation Name";
                        GrdSub[0, 3] = "SubContractor Code";
                        GrdSub[0, 4] = "SubContractor Name";
                        GrdSub[0, 5] = "Part Code";
                        GrdSub[0, 6] = "Customer Part No";
                        GrdSub[0, 7] = "Part Name";
                        GrdSub[0, 8] = "Qty";
                        GrdSub[0, 9] = "Rate";
                        GrdSub[0, 10] = "Total Cost";




                        GrdSub.set_ColWidth(0, 200);
                        GrdSub.set_ColWidth(1, 150);
                        GrdSub.set_ColWidth(2, 200);
                        GrdSub.set_ColWidth(3, 150);
                        GrdSub.set_ColWidth(4, 200);
                        GrdSub.set_ColWidth(5, 250);
                        GrdSub.set_ColWidth(6, 150);
                        GrdSub.set_ColWidth(7, 100);
                        GrdSub.set_ColWidth(8, 150);
                        GrdSub.set_ColWidth(7, 100);
                        GrdSub.set_ColWidth(8, 150);

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdSub.Rows = GrdSub.Rows + 1;
                            GrdSub[GrdSub.Rows - 1, 0] = dtM.Rows[i]["ProductType"].ToString();
                            GrdSub[GrdSub.Rows - 1, 1] = dtM.Rows[i]["OperationCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 2] = dtM.Rows[i]["OperationName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 3] = dtM.Rows[i]["SubContractCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 4] = dtM.Rows[i]["SubContractName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 5] = dtM.Rows[i]["ItemCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 6] = dtM.Rows[i]["CustomerPartNo"].ToString();
                            GrdSub[GrdSub.Rows - 1, 7] = dtM.Rows[i]["ItemName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 8] = dtM.Rows[i]["Qty"].ToString();
                            GrdSub[GrdSub.Rows - 1, 9] = dtM.Rows[i]["Rate"].ToString();

                            GrdSub[GrdSub.Rows - 1, 10] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 8]) * Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 9]),3).ToString("N3");

                            j++;
                        }
                        //SW.SWRowHeaderNoComp(GrdSub);
                        GrdSub.Subtotal(AggregateEnum.Clear);
                        for (int c = 8; c < 11; c++)
                        {
                            GrdSub.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                            GrdSub.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                        GrdSub[GrdSub.Rows - 1, 10] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 10]));
                    }
                }
                else
                {
                    GrdSub.DataSource = null;
                    GrdSub.Rows = 1;
                    GrdSub.Cols = 12;
                    GrdSub.FixedRows = 1;
                    //GrdSub.FixedCols = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectProductRptNew(TxtSubCode.Text, TxtItemCode.Text, TxtOprecode.Text, CmbInvType.Text, TxtFrom.Text, TxtTo.Text, "Detailed1");
                    if (dtM.Rows.Count > 0)
                    {
                        GrdSub.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdSub.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdSub.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdSub.AllowDragging = AllowDraggingEnum.Both;
                        GrdSub.AllowFreezing = AllowFreezingEnum.Both;

                        GrdSub[0, 0] = "Item Type";
                        GrdSub[0, 1] = "Part Code";
                        GrdSub[0, 2] = "Customer Part No";
                        GrdSub[0, 3] = "Part Name";
                        GrdSub[0, 4] = "SubContract Code";
                        GrdSub[0, 5] = "SubContract Name";
                        GrdSub[0, 6] = "Operation Code";
                        GrdSub[0, 7] = "Operation Name";
                        GrdSub[0, 8] = "Qty";
                        GrdSub[0, 9] = "Rate";
                        GrdSub[0, 10] = "Total Operation Cost";
                        GrdSub[0, 11] = "Total Cost Of The Fg";





                        GrdSub.set_ColWidth(0, 200);
                        GrdSub.set_ColWidth(1, 100);
                        GrdSub.set_ColWidth(2, 150);
                        GrdSub.set_ColWidth(3, 200);
                        GrdSub.set_ColWidth(4, 150);
                        GrdSub.set_ColWidth(5, 150);
                        GrdSub.set_ColWidth(6, 200);
                        GrdSub.set_ColWidth(7, 100);

                        GrdSub.set_ColWidth(8, 150);
                        GrdSub.set_ColWidth(9, 150);
                        GrdSub.set_ColWidth(10, 100);

                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdSub.Rows = GrdSub.Rows + 1;
                            GrdSub[GrdSub.Rows - 1, 0] = dtM.Rows[i]["ProductType"].ToString();

                            GrdSub[GrdSub.Rows - 1, 1] = dtM.Rows[i]["ItemCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 2] = dtM.Rows[i]["CustomerPartNo"].ToString();
                            GrdSub[GrdSub.Rows - 1, 3] = dtM.Rows[i]["ItemName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 4] = dtM.Rows[i]["SubContractCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 5] = dtM.Rows[i]["SubContractName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 6] = dtM.Rows[i]["OperationCode"].ToString();
                            GrdSub[GrdSub.Rows - 1, 7] = dtM.Rows[i]["OperationName"].ToString();
                            GrdSub[GrdSub.Rows - 1, 8] = dtM.Rows[i]["Qty"].ToString();
                            GrdSub[GrdSub.Rows - 1, 9] = dtM.Rows[i]["Rate"].ToString();

                            //GrdSub[GrdSub.Rows - 1, 10] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 8]) * Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 9]));
                              
                            GrdSub[GrdSub.Rows - 1, 10] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 8]) * Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 9]),3).ToString("N3");
                            GrdSub[GrdSub.Rows - 1, 11] = Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 10]);
                        }
                        //SW.SWRowHeaderNoComp(GrdSub);
                        GrdSub.Subtotal(AggregateEnum.Clear);
                        for (int c = 8; c < 12; c++)
                        {
                            GrdSub.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                            GrdSub.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        }
                        GrdSub[GrdSub.Rows - 1, 11] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 11]));
                        GrdSub[GrdSub.Rows - 1, 10] = Math.Round(Convert.ToDouble(GrdSub[GrdSub.Rows - 1, 10]));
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
                if (Cmbtypes.Text != "")
                {
                    LoadReport1();
                }
                else
                {
                    MessageBox.Show("Type should not be empty");
                    return;
                }

                  
                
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
                    //Environment.Exit(0);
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
              SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdSub.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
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

      
       

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdSub.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdSub.PrintGrid("Product",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void Cmbtypes_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbtypes.Text == "Product Type Wise")
            {
                label6.Visible = true;
                CmbInvType.Visible = true;
                Lblitemcode.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label5.Visible = true;
                TxtOprecode.Visible = true;
                TxtOperationName.Visible = true;
                LblLoc.Visible = false;
                TxtSubCode.Visible = false;
                TxtSubcName.Visible = false;

            }
            else
            {
                LblLoc.Visible = true;
                TxtSubCode.Visible = true;
                TxtSubcName.Visible = true;
                Lblitemcode.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label6.Visible = false;
                CmbInvType.Visible = false;
                label5.Visible = false;
                TxtOprecode.Visible = false;
                TxtOperationName.Visible = false;

            }
        }

        private void TxtSubCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Subcontractor");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
            FrmV.Show(this);
        }

        private void TxtSubCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                  if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Subcontractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
             
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Subcontractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Itemcode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
            FrmV.Show(this);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOprecode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Operation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
            FrmV.Show(this);
        }

        private void TxtOprecode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOprecode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductRpt");
                    FrmV.Show(this);
                    e.Handled = true;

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
