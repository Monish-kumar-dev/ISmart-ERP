using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;

namespace  SWOT_MFG
{
    public partial class Summary : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public Summary()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                LoadBindReport();
                FlxGrdIn.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LoadBindReport()
        {
            if (TxtFrom.Text != "")
            {
                DataTable dt = new DataTable();
                dt = BL.SelectSummary(TxtReceipt.Text, TxtCustomerCode.Text, "ReceiptSummary", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), TxtCustcde.Text);
                DataTable dt1 = new DataTable();


                FlxGrdIn.AllowMerging = AllowMergingEnum.Free;
                FlxGrdIn.Rows = 2;
                FlxGrdIn.FixedRows = 2;
                FlxGrdIn.Cols = 9;
                FlxGrdIn.set_MergeRow(0, true);
                FlxGrdIn.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, 8, TxtCustomerName.Text);
              //  FlxGrdIn.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 1, 0, 8,CenterTo);
                FlxGrdIn[FlxGrdIn.Rows - 1, 0] = "Sl No.";
                FlxGrdIn[FlxGrdIn.Rows - 1, 1] = "Bill No";
                FlxGrdIn[FlxGrdIn.Rows - 1, 2] = "Bill Date";
                FlxGrdIn[FlxGrdIn.Rows - 1, 3] = "Part No";
                FlxGrdIn[FlxGrdIn.Rows - 1, 4] = "Part Name";
                FlxGrdIn[FlxGrdIn.Rows - 1, 5] = "Qty";
                FlxGrdIn[FlxGrdIn.Rows - 1, 6] = "Due Date";
                FlxGrdIn[FlxGrdIn.Rows - 1, 7] = "Over Due Days";
                FlxGrdIn[FlxGrdIn.Rows - 1, 8] = "Over Due Amt";


                if (dt.Rows.Count > 0)
                {
                    for (int j = 0; j < dt.Rows.Count; j++)
                    {
                        FlxGrdIn.Rows = FlxGrdIn.Rows + 1;
                        FlxGrdIn[FlxGrdIn.Rows - 1, 0] = dt.Rows[j]["SINo"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 1] = dt.Rows[j]["BillNo"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 2] = dt.Rows[j]["BillDate"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 3] = dt.Rows[j]["Part No"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 4] = dt.Rows[j]["Part Name"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 5] = dt.Rows[j]["Qty"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 6] = dt.Rows[j]["Due Date"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 7] = dt.Rows[j]["Over Due Days"].ToString();
                        FlxGrdIn[FlxGrdIn.Rows - 1, 8] = dt.Rows[j]["Over Due Amt"].ToString();
                    }
                }

                FlxGrdIn.AutoSizeCols();
            }
            else
            {
                MessageBox.Show("As On Date should not be Empty", SW.strCompanyName);
            }



            ////FlxGrdIn.DataSource = null;
            ////DataTable dt = new DataTable();
            ////Cursor.Current = Cursors.WaitCursor;
          
            ////    Cursor.Current = Cursors.WaitCursor;
            ////    dt = BL.SelectSummary(TxtReceipt.Text, TxtCustomerCode.Text, "ReceiptSummary", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), TxtCustcde.Text);
            ////    if (dt.Rows.Count > 0)
            ////    {
            ////        FlxGrdIn.DataSource = dt;
            ////        FlxGrdIn.AutoSizeCols();
            ////        Cursor.Current = Cursors.Default;
            ////    }
         

            
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            //if (TxtFrom.Text != "")
            //{
            //    if (TxtTo.Text != "")
            //    {
            //        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //        {
            //            TxtFrom.Text = "";
            //            TxtFrom.Focus();
            //        }
            //    }
            //}            
             
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            //if (TxtTo.Text != "")
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
            //        {
            //            TxtTo.Text = "";
            //            TxtTo.Focus();
            //        }
            //    }
            //}
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {  
            if (DTP2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //if (TxtFrom.Text != "")
            //{
            //    if (TxtTo.Text != "")
            //    {
            //        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //        {
            //            TxtFrom.Text = "";
            //            TxtFrom.Focus();
            //        }
            //    }
            //}    
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //if (TxtTo.Text != "")
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
            //        {
            //            TxtTo.Text = "";
            //            TxtTo.Focus();
            //        }
            //    }
            //}
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtReceipt.Clear();
            FlxGrdIn.DataSource = null;
            CmpReportType.SelectedIndex = -1;
            TxtCustomerCode.Clear();
            TxtCustcde.Clear();
            TxtCustomerName.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdIn.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
          
        }

        private void BtnPrnt_Click(object sender, EventArgs e)
        {
            PrintDocument pdc = FlxGrdIn.PrintParameters.PrintDocument;
            pdc.DefaultPageSettings.Landscape = true;
            Margins m = pdc.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdIn.PrintGrid("Subtotals", PrintGridFlags.ShowPreviewDialog | PrintGridFlags.ActualSize);
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "BillNo":
                        SW.SWComSearch("SummaryCallSearch", "BillNo", "BillNo", TxtCustomerCode.Text, TxtCustcde.Text, "", "", "", "", "", "", "");
                        break;

                    case "PartNo":
                        SW.SWComSearch("SummaryCallSearch", "PartNo", "PartNo", TxtReceipt.Text, TxtCustcde.Text, "", "", "", "", "", "", "");
                        break;

                    case "Customer":
                        SW.SWComSearch("SummaryCallSearch", "Customer", "Customer", TxtReceipt.Text, TxtCustomerCode.Text, "", "", "", "", "", "", "");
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
                    case "BillNo":
                        TxtReceipt.Text = FrmViewNew.listvar;   
                        break;
                    case "PartNo":
                        TxtCustomerCode.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Customer":
                        TxtCustcde.Text = FrmViewNew.listvar;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtItemCo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {   
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                Callsearch("SubConco");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("SubConco");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSup_KeyPress(object sender, KeyPressEventArgs e)
        {           
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubConco");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SC_IncomingGST_Load(object sender, EventArgs e)
        {
            //this.Text = "SCIncomingGST";
            //this.Text = "SCOutwardGST";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtReceipt.Clear();
            FlxGrdIn.DataSource = null;
        }

        private void TxtReceipt_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BillNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReceipt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("BillNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReceipt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BillNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PartNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("PartNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcde_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcde_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcde_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Summaryrpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
    }
}
