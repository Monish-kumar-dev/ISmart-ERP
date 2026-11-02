using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;


namespace SWOT_MFG
{
    public partial class FrmProductionItemSummaryReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction;
        SqlConnection con;
        DataTable dt = new DataTable();
        public FrmProductionItemSummaryReport()
        {
            InitializeComponent();
        }

        private void FrmProcessDayWiseMIS_Load(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void FlexAdjuster_Click(object sender, EventArgs e)
        {

        }

        private void BtnShow_Click(object sender, EventArgs e)
        {

        }
        private void button2_Click(object sender, EventArgs e)
        {
            DataTable shift = new DataTable();
            DataTable Item = new DataTable();
            DataTable Qty = new DataTable();
            if (cmbType.Text != "")
            {
                //if (cmbType.Text == "Details")
                //{
                //    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                  
                //       DataTable Data1 = new DataTable();
                //       Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnProcess", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                //        FlexProcess.DataSource = Data1;
                //        FlexProcess.AllowMerging = AllowMergingEnum.Free;
                //        FlexProcess.set_MergeCol(0, true);
                //        FlexProcess.set_MergeCol(1, true);
                //        FlexProcess.set_MergeCol(2, true);
                //}
                //else
                //{
                //    FlexProcess.AutoSizeCols();
                //    DataTable Data1 = new DataTable();
                //    Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnProcessSummary", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                //    FlexProcess.DataSource = Data1;
                  
                   
                //}



                //if (cmbType.Text == "Machine wise")
                //{
                //    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                //    DataTable Data1 = new DataTable();
                //    Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnMachineWise", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                //    FlexProcess.DataSource = Data1;
                //    FlexProcess.AllowMerging = AllowMergingEnum.Free;
                //    FlexProcess.set_MergeCol(0, true);
                //    FlexProcess.set_MergeCol(1, true);
                //    FlexProcess.set_MergeCol(2, true);
                //    FlexProcess.set_MergeCol(3, true);
                //    FlexProcess.set_MergeCol(4, true);
                //    FlexProcess.set_MergeCol(19, true);
                //    FlexProcess.set_MergeCol(20, true);
                //    //FlexProcess.set_MergeCol(5, true);
                //    //FlexProcess.set_MergeCol(6, true);
                //    //FlexProcess.set_MergeCol(7, true);
                //}

                if (cmbType.Text == "Machine wise")
                {
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    if (TxtItemcode.Text != "")
                    {
                        DataTable Data1 = new DataTable();
                        Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnMachineWise", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                        FlexProcess.DataSource = Data1;
                        FlexProcess.AllowMerging = AllowMergingEnum.Free;
                        FlexProcess.set_MergeCol(0, true);
                        //FlexProcess.set_MergeCol(1, true);
                        //FlexProcess.set_MergeCol(2, true);
                        //FlexProcess.set_MergeCol(3, true);
                        //FlexProcess.set_MergeCol(4, true);
                        //FlexProcess.set_MergeCol(5, true);
                        //FlexProcess.set_MergeCol(6, true);
                        //FlexProcess.set_MergeCol(7, true);
                        //FlexProcess.set_MergeCol(8, true);
                        //FlexProcess.set_MergeCol(9, true);
                        //FlexProcess.set_MergeCol(10, true);
                        //FlexProcess.set_MergeCol(11, true);
                        //FlexProcess.set_MergeCol(12, true);
                        //FlexProcess.set_MergeCol(13, true);
                        //FlexProcess.set_MergeCol(14, true);
                        //FlexProcess.set_MergeCol(15, true);
                        //FlexProcess.set_MergeCol(16, true);
                        //FlexProcess.set_MergeCol(19, true);
                        //FlexProcess.set_MergeCol(20, true);
                        //new
                        //  FlexProcess.set_MergeCol(22, true);
                        //   FlexProcess.set_MergeCol(23, true);

                        //FlexProcess.set_MergeCol(7, true);
                    }
                    else if (TxtItemcode.Text == "")
                    {
                        DataTable Data1 = new DataTable();
                        Data1 = BL.SelectITEMPRODUCTION("", "", "BtnMachineWise", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                        FlexProcess.DataSource = Data1;
                        FlexProcess.AllowMerging = AllowMergingEnum.Free;
                        FlexProcess.set_MergeCol(0, true);
                    }
                }
                else if (cmbType.Text == "Details wise")
                {
                    FlexProcess.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    DataTable Data1 = new DataTable();
                    Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnProcess", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                    FlexProcess.DataSource = Data1;
                    FlexProcess.AllowMerging = AllowMergingEnum.Free;
                    FlexProcess.set_MergeCol(0, true);
                    FlexProcess.set_MergeCol(1, true);
                    FlexProcess.set_MergeCol(2, true);
                }
                else if (cmbType.Text == "Summary wise")
                {
                    FlexProcess.AutoSizeCols();
                    DataTable Data1 = new DataTable();
                    Data1 = BL.SelectITEMPRODUCTION("", TxtItemcode.Text, "BtnProcessSummary", DTP1.Text, DTP2.Text, "", TxtLocCode.Text);
                    FlexProcess.DataSource = Data1;


                }
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                cmbType.Focus();
                return;
            }
            FlexProcess.AutoSizeCols();
            FlexProcess.AllowSorting = AllowSortingEnum.None;

        }

        private void ChkCategoryAll_CheckedChanged(object sender, EventArgs e)
        {

            if (ChkCategoryAll.Checked == true)
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCategory.Items.Count; i++)
                {
                    ChkListCategory.SetItemChecked(i, false);
                }
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Process":
                        SW.SWComSearch("ItemProductionSummaryCallsearch", "Itemcode", "Process", TxtLocCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("ItemProductionSummaryCallsearch", "LocationCode", "Location", "", "", "", "", "", "", "", "", "");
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
                    case "Process":
                        TxtItemcode.Text = FrmViewNew.listvar;
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            System.Data.DataTable Data = new System.Data.DataTable();
            cmbType.SelectedIndex = -1;
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemcode.Clear();
            FlexProcess.DataSource = null;
            //FlexProcess.Rows = 1;
            
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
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
                PrintGridFlags.ActualSize);
        }

        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Process");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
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

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Process");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_Enter(object sender, EventArgs e)
        {
            LblF1Help.Visible = true;
        }

        private void TxtItemcode_Leave(object sender, EventArgs e)
        {
            LblF1Help.Visible = false;
        }

        private void cmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (cmbType.Text == "PROCESS WISE")
            //{
            //    LblS1.Visible = true;
            //    LblScCode.Visible = true;
            //    TxtItemcode.Visible = true;
            //    LblF1Help.Visible = true;
            //}
            //else
            //{
            //    LblS1.Visible = false;
            //    LblScCode.Visible = false;
            //    TxtItemcode.Visible = false;
            //    LblF1Help.Visible = false;
            //}
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemProductionSummary");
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
