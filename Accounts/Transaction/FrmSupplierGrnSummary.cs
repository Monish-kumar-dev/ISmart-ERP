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

namespace SWOT_MFG
{
    public partial class FrmSupplierGrnSummary : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public FrmSupplierGrnSummary()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmpReportType.Text != "")
                {
                    LoadBindReport();
                    FlxGrdSupGrn.AutoSizeCols();
                }
                else
                {
                    MessageBox.Show("Please Select The Party Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadBindReport()
        {
            FlxGrdSupGrn.DataSource = null;
            DataTable dt = new DataTable();
            Cursor.Current = Cursors.WaitCursor;
            if (CmpReportType.Text == "Supplier")
            {
                if (cmbType.Text == "Item-Wise")
                {
                    Cursor.Current = Cursors.WaitCursor;
                    dt = BL.SelectGrnSummary(TxtCode.Text, "SupGrnSummary", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtGrnNo.Text, TxtLocation.Text);
                    if (dt.Rows.Count > 0)
                    {
                        FlxGrdSupGrn.DataSource = dt;
                        FlxGrdSupGrn.AutoSizeCols();
                        Cursor.Current = Cursors.Default;
                    }
                }
                else
                {
                    Cursor.Current = Cursors.WaitCursor;
                    dt = BL.SelectGrnSummary(TxtCode.Text, "SupGrnSummaryBill", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), TxtGrnNo.Text, TxtLocation.Text);
                    if (dt.Rows.Count > 0)
                    {
                        FlxGrdSupGrn.DataSource = dt;
                        FlxGrdSupGrn.AutoSizeCols();
                        Cursor.Current = Cursors.Default;
                    }
                }
            }
            else if (CmpReportType.Text == "SubContractor")
            {
                if (cmbType.Text == "Item-Wise")
                {
                    Cursor.Current = Cursors.WaitCursor;
                    dt = BL.SelectGrnSummary(TxtCode.Text, "ScGrnSummary", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "", TxtLocation.Text);
                    if (dt.Rows.Count > 0)
                    {
                        FlxGrdSupGrn.DataSource = dt;
                        FlxGrdSupGrn.AutoSizeCols();
                        Cursor.Current = Cursors.Default;
                    }
                }
                else
                {
                    Cursor.Current = Cursors.WaitCursor;
                    dt = BL.SelectGrnSummary(TxtCode.Text, "ScGrnSummaryBill", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "", TxtLocation.Text);
                    if (dt.Rows.Count > 0)
                    {
                        FlxGrdSupGrn.DataSource = dt;
                        FlxGrdSupGrn.AutoSizeCols();
                        Cursor.Current = Cursors.Default;
                    }
                }
            }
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
                        TxtFrom.Focus();
                    }
                }
            }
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
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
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
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "";
                        TxtFrom.Focus();
                    }
                }
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtCode.Clear();
            TxtGrnNo.Clear();
            TxtLocation.Clear();
            FlxGrdSupGrn.DataSource = null;
            CmpReportType.SelectedIndex = -1;
            cmbType.SelectedIndex = 0;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                //SaveFileDialog sfd = new SaveFileDialog();
                //sfd.Filter = "Excel (*.xls)|*.xls";
                //if (sfd.ShowDialog() == DialogResult.OK)
                //{
                //    System.Diagnostics.Process.Start(sfd.FileName);
                //}
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdSupGrn.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
            PrintDocument pdc = FlxGrdSupGrn.PrintParameters.PrintDocument;
            pdc.DefaultPageSettings.Landscape = true;
            Margins m = pdc.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdSupGrn.PrintGrid("Subtotals", PrintGridFlags.ShowPreviewDialog | PrintGridFlags.ActualSize);
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "LocationCode":
                        SW.SWComSearch("GrnSummaryCallSearch", "LocationCode", "LocationCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Code":
                        SW.SWComSearch("GrnSummaryCallSearch", "PCode", "Code", "", "", "", "", "", "", "", "", "");
                        break;
                    case "GRNNO":
                        SW.SWComSearch("GrnSummaryCallSearch", "GRNNO", "GRNNO", TxtCode.Text, SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;
                        
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
        

        private void FrmSupplierGrnSummary_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtCode.Clear();
            cmbType.SelectedIndex = 0;
            FlxGrdSupGrn.DataSource = null;
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Code":
                        TxtCode.Text = FrmViewNew.listvar;
                        break;
                    case "GRNNO":
                        TxtGrnNo.Text = FrmViewNew.listvar;
                        break;
                    case "LocationCode":
                        TxtLocation.Text = FrmViewNew.listvar;
                        break;
                        
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Code");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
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

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Code");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GRNNO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("GRNNO");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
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

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GRNNO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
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

        private void TxtLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmSupplierGrnSummary");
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
