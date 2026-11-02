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
    public partial class CustCompRep : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public CustCompRep()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        
        private void InvoiceReport_Load(object sender, EventArgs e)
        {
          

           TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
        }

        public void Callsearch(string _strOpt)
        {
            try
            {

                switch (_strOpt)
                {
                    case "EntryNoReport":
                        SW1.SWComSearch("MarketingCallsearch2", "EntryNoReport", "EntryNoReport", TxtCustCode.Text, TxtInvoiceNo.Text,TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;

                    case "EditCustomerCodeRep":
                        SW1.SWComSearch("MarketingCallsearch2", "EditCustomerCodeRep", "EditCustomerCodeRep", TxtEntryNo.Text,TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;

                    case "EditInvoiceRep":
                        SW1.SWComSearch("MarketingCallsearch2", "EditInvoiceRep", "EditInvoiceRep", TxtEntryNo.Text, TxtInvoiceNo.Text, TxtFrom.Text, TxtTo.Text,  "", "", "", "", "");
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
                    case "EntryNoReport":
                        TxtEntryNo.Text = FrmViewNew.listvar;

                        break;

                    case "EditCustomerCodeRep":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "EditInvoiceRep":
                        TxtInvoiceNo.Text = FrmViewNew.listvar;
                       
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
           
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
           
        }

        private void txtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {


                Callsearch("EditCustomerCodeRep");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                FrmV.ShowDialog(this);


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
                if ((int)e.KeyCode == keyCode)
                {
                    

                    Callsearch("EditCustomerCodeRep");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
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

        private void txtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

            
                    Callsearch("EditCustomerCodeRep");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            TxtEntryNo.Clear();
            TxtInvoiceNo.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            GrdInv.Rows = 1;
        }

        public void LoadReport1()
        {
            GrdInv.Visible = true;
            groupBox3.Visible = false;
            groupBox2.Visible = false;
            GrdInv.Cols = 20;
            GrdInv.Rows = 3;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            dt = Bl.SelectCustComplaint("BtnProcess", TxtEntryNo.Text, TxtCustCode.Text, "", TxtFrom.Text, TxtTo.Text, "", "", "");
            if (dt.Rows.Count > 0)
            {
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdInv.AllowDragging = AllowDraggingEnum.Both;
                GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                GrdInv[0, 0] = "SI.No";
                GrdInv[0, 1] = "ENTRY NO";
                GrdInv[0, 2] = "DATE OF COMPLAINT";
                GrdInv[0, 3] = "CUSTOMER NAME";
                GrdInv[0, 4] = "COMPLAINT DOCUMENTS";
                GrdInv[0, 5] = "DETAILS OF COMPLAINT";
                GrdInv[0, 6] = "JUSTIFIED OR UNJUSTIFIED";
                GrdInv[0, 7] = "PRN";
                GrdInv[0, 8] = "PRN DISPATCH DATE";
                GrdInv[0, 9] = "PRODUCT";
                GrdInv[0, 10] = "ITEM DESCRIPTION";
                GrdInv[0, 11] = "RESP DEPT";
                GrdInv[0, 12] = "QTY GOT REJECTED";
                GrdInv[0, 13] = "UOM";
                GrdInv[0, 14] = "LOT SIZE";
                GrdInv[0, 15] = "VALUE OF REJECTION(Rs)";
                GrdInv[0, 16] = "PO AMOUNT(Rs)";
                GrdInv[0, 17] = "STATUS";
                GrdInv[0, 18] = "ANALYSIS DOCUMENTS";
                GrdInv[0, 19] = "ACTION TAKEN";
                

                GrdInv.set_ColWidth(0, 75);
                GrdInv.set_ColWidth(1, 200);
                GrdInv.set_ColWidth(2, 150);
                GrdInv.set_ColWidth(3, 200);
                GrdInv.set_ColWidth(4, 180);
                GrdInv.set_ColWidth(5, 110);
                GrdInv.set_ColWidth(6, 150);
                GrdInv.set_ColWidth(7, 120);
                GrdInv.set_ColWidth(8, 110);
                GrdInv.set_ColWidth(9, 200);
                GrdInv.set_ColWidth(11, 220);
                GrdInv.set_ColWidth(11, 100);
                GrdInv.set_ColWidth(12, 100);
                GrdInv.set_ColWidth(13, 100);
                GrdInv.set_ColWidth(14, 100);
                GrdInv.set_ColWidth(15, 100);
                GrdInv.set_ColWidth(16, 100);
                GrdInv.set_ColWidth(17, 100);
                GrdInv.set_ColWidth(18, 100);
                GrdInv.set_ColWidth(19, 100);


                for (int k = 0; k < GrdInv.Cols - 1; k++)
                {
                    GrdInv[1, k] = SW.strCompanyName + " Work Order Report Between " + TxtFrom.Text + " - " + TxtTo.Text;
                }


                GrdInv[2, 0] = "SI.No";
                GrdInv[2, 1] = "ENTRY NO";
                GrdInv[2, 2] = "DATE OF COMPLAINT";
                GrdInv[2, 3] = "CUSTOMER NAME";
                GrdInv[2, 4] = "COMLAINT DOCUMENTS";
                GrdInv[2, 5] = "DETAILS OF COMPLAINT";
                GrdInv[2, 6] = "JUSTIFIED OR UNJUSTIFIED";
                GrdInv[2, 7] = "PRN";
                GrdInv[2, 8] = "PRN DISPATCH DATE";
                GrdInv[2, 9] = "PRODUCT";
                GrdInv[2, 10] = "ITEM DESCRIPTION";
                GrdInv[2, 11] = "RESP DEPT";
                GrdInv[2, 12] = "QTY GOT REJECTED";
                GrdInv[2, 13] = "UOM";
                GrdInv[2, 14] = "LOT SIZE";
                GrdInv[2, 15] = "VALUE OF REJECTION(Rs)";
                GrdInv[2, 16] = "PO AMOUNT(Rs)";
                GrdInv[2, 17] = "STATUS";
                GrdInv[2, 18] = "ANALYSIS DOCUMENTS";
                GrdInv[2, 19] = "ACTION TAKEN";
    




                GrdInv.set_RowHidden(1, true);
                GrdInv.set_RowHidden(2, true);
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 0, 1, GrdInv.Cols - 1, Color.LightGray);
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, GrdInv.Cols - 1, true);
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 2, 0, 2, GrdInv.Cols - 1, true);
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 0, 2, GrdInv.Cols - 1, Color.LightBlue);
                GrdInv.set_MergeRow(1, true);
                int j = 0;
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdInv.Rows = GrdInv.Rows + 1;
                    GrdInv[GrdInv.Rows - 1, 0] = i + 1;
                    GrdInv[GrdInv.Rows - 1, 1] = dt.Rows[i]["EntryNo"].ToString();

                    if (dt.Rows[i]["EntryDate"].ToString() != "")
                    {
                        GrdInv[GrdInv.Rows - 1, 2] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        GrdInv[GrdInv.Rows - 1, 2] = "";
                    }
                    GrdInv[GrdInv.Rows - 1, 3] = dt.Rows[i]["CustomerName"].ToString();

                    GrdInv[GrdInv.Rows - 1, 4] = "";
                    GrdInv[GrdInv.Rows - 1, 5] = dt.Rows[i]["DetailsOfComplaint"].ToString();
                    GrdInv[GrdInv.Rows - 1, 6] = dt.Rows[i]["Justified"].ToString();

                    GrdInv[GrdInv.Rows - 1, 7] = dt.Rows[i]["WoNo"].ToString();
                    if (dt.Rows[i]["OutwardDate"].ToString() != "")
                    {
                        GrdInv[GrdInv.Rows - 1, 8] = Convert.ToDateTime(dt.Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        GrdInv[GrdInv.Rows - 1, 8] = "";
                    }
               
                   
                    GrdInv[GrdInv.Rows - 1, 9] = dt.Rows[i]["SubGroupName"].ToString();
                   
                    GrdInv[GrdInv.Rows - 1, 10] = dt.Rows[i]["ItemName"].ToString();
                     string S = SW.SWGet_Name("ItemCode","Tbl_ItemHd","ItemName",dt.Rows[i]["ItemName"].ToString());
                    GrdInv[GrdInv.Rows - 1, 11] = dt.Rows[i]["SubGroupName"].ToString();
                    GrdInv[GrdInv.Rows - 1, 12] = dt.Rows[i]["Qty"].ToString();
                    if (dt.Rows[i]["WoNo"].ToString() != "")
                    {
                        GrdInv[GrdInv.Rows - 1, 13] = SW.SWGet_NameTwo("Uom", "ViwWoAmd", "WoNo", dt.Rows[i]["WoNo"].ToString(), "PartNo", S);
                    }
                    else
                    {
                        GrdInv[GrdInv.Rows - 1, 13] = "";
                    }
                    GrdInv[GrdInv.Rows - 1, 14] = dt.Rows[i]["LotSize"].ToString();
                    GrdInv[GrdInv.Rows - 1, 15] = dt.Rows[i]["Subtotal"].ToString();
                    GrdInv[GrdInv.Rows - 1, 16] = dt.Rows[i]["WoValue"].ToString();
                    GrdInv[GrdInv.Rows - 1, 17] = dt.Rows[i]["Status"].ToString();
                    GrdInv[GrdInv.Rows - 1, 18] = "";
                    GrdInv[GrdInv.Rows - 1, 19] = dt.Rows[i]["ActionTaken"].ToString();
                



                    j++;
                }
                GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                GrdInv.set_MergeCol(7, true);
                GrdInv.set_MergeCol(14, true);
                GrdInv.set_MergeCol(15, true);
                GrdInv.set_MergeCol(16, true);
                GrdInv.set_MergeCol(17, true);
                GrdInv.set_MergeCol(19, true);

                //GrdInv.Subtotal(AggregateEnum.Clear);
                //for (int c = 7; c < 8; c++)
                //{

                //    GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                //    GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;

                //}
                GrdInv.AutoSizeCols();



            }


        }


         private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport1();
        }
      
        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            //if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            //{
            //    TxtFrom.Text = "";
            //    MessageBox.Show("Date Should be with The current Accounting year",SW.strCompanyName);
            //}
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


                Callsearch("EntryNoReport");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                FrmV.ShowDialog(this);
               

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
                    Callsearch("EntryNoReport");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                    FrmV.ShowDialog(this);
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
                    Callsearch("EntryNoReport");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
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
                GrdInv.set_RowHidden(1, false);
                GrdInv.set_RowHidden(2, false);
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
                GrdInv.set_RowHidden(1, true);
                GrdInv.set_RowHidden(2, true);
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

        private void TxtCustCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
            TxtCustCode.Clear();
            TxtCustName.Clear();
            
            TxtEntryNo.Clear();
            
            CmbPrint.SelectedIndex = 0;
            GrdInv.Rows = 1;
        }

        private void CmbInvType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
           
        }

        private void TxtProdCode_TextChanged(object sender, EventArgs e)
        {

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

        private void CmbRptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtCustPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {


                Callsearch("EditInvoiceRep");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliantReport");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustPoNo_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("EditInvoiceRep");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerCompliantReport");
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

        private void TxtCustPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("EditInvoiceRep");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerCompliantReport");
                    FrmV.Show(this);
                    e.Handled = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInv_MouseClick(object sender, MouseEventArgs e)
        {
            
            int selectedRow = GrdInv.Row;
            if (GrdInv.ColSel == 4)
            {

                DataTable DT = new DataTable();
                DataTable DT1 = new DataTable();


                DataTable Found1 = new DataTable();
                dt = Bl.SelectCustComplaint("BtnProcess1", Convert.ToString(GrdInv[selectedRow, 1]), "", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");



                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdFeasibilityRev.Rows.Add();
                        TxtInnEntryNo.Text = dt.Rows[i]["InnEntryNo"].ToString();
                        if (dt.Rows[i]["InnEntryDate"].ToString() != "")
                        {
                            TxtInnerEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnEntryDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtInnerEntryDate.Text = "";
                        }
                        TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                        TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                        GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                        GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                        GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                    }
                    SW.SWRowHeaderNo(GrdFeasibilityRev);

                }
                GrdInv.Visible = false;
                groupBox3.Visible = true;
                groupBox2.Visible = false;


            }

            if (GrdInv.ColSel == 18)
            {

                DataTable DT = new DataTable();
                DataTable DT1 = new DataTable();


                DataTable Found1 = new DataTable();
                dt = Bl.SelectCustComplaint("BtnProcess2", Convert.ToString(GrdInv[selectedRow, 1]), "", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");



                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCustCompApp.Rows.Add();
                        TxtInnAppEntryNo.Text = dt.Rows[i]["InnAppEntryNo"].ToString();
                        if (dt.Rows[i]["InnAppEntryDate"].ToString() != "")
                        {
                            TxtAppEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnAppEntryDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtAppEntryDate.Text = "";
                        }
                        TxtInnAppCustCode.Text = dt.Rows[i]["InnAppCustomerCode"].ToString();
                        TxtInnAppCustName.Text = dt.Rows[i]["InnAppCustomerName"].ToString();
                        GrdCustCompApp.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                        GrdCustCompApp.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                        //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                        //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                        GrdCustCompApp.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                    }
                    SW.SWRowHeaderNo(GrdFeasibilityRev);

                }

                GrdInv.Visible = false;
                groupBox3.Visible = false;
                groupBox2.Visible = true;
            }
           
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    
                    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                    }
                    
                }

            }
        }

        private void GrdCustCompApp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCustCompApp.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdCustCompApp.CurrentRow.Cells[0].Value) != "")
                {

                    if (Convert.ToString(GrdCustCompApp.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdCustCompApp.CurrentRow.Cells[4].Value));
                    }

                }

            }
        }
    }
}
