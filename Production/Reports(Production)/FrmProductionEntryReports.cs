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
using C1.C1Excel;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmProductionEntryReports : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmProductionEntryReports()
        {
            InitializeComponent();
        }


        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "FG":
                        SW.SWComSearch("ProductionEntryReports", "FG", "FG", TxtMacCode.Text, TxtRetCode.Text, TxtOpCode.Text, DTP1.Text, DTP2.Text, "", "", "", "");
                        break;

                    case "Operator":
                        SW.SWComSearch("ProductionEntryReports", "Operator", "Operator", TxtItemCode.Text, TxtMacCode.Text, TxtRetCode.Text, DTP1.Text, DTP2.Text, "", "", "", "");
                        break;

                    case "Machine":
                        SW.SWComSearch("ProductionEntryReports", "Machine", "Machine", TxtItemCode.Text, TxtRetCode.Text, TxtOpCode.Text,  DTP1.Text, DTP2.Text, "", "", "", "");
                        break;

                    case "RetItem":
                        SW.SWComSearch("ProductionEntryReports", "RetItem", "RetItem", TxtItemCode.Text, TxtMacCode.Text, TxtOpCode.Text, DTP1.Text, DTP2.Text, "", "", "", "");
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
                    case "FG":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Operator":
                        TxtOpCode.Text = FrmViewNew.listvar;
                        TxtOpName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Machine":
                        TxtMacCode.Text = FrmViewNew.listvar;
                        TxtMacName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "RetItem":
                        TxtRetCode.Text = FrmViewNew.listvar;
                        TxtRetName.Text = FrmViewNew.ListSubVar;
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
            FlxProEntryReport.DataSource = null;
            DataTable dt = new DataTable();
            dt = BL.ProductionEntryReport("", TxtItemCode.Text, TxtMacCode.Text, TxtRetCode.Text, TxtOpCode.Text, DTP1.Text, DTP2.Text, "Select");
            if (dt.Rows.Count > 0)
            {
                FlxProEntryReport.DataSource = dt;
                FlxProEntryReport.AutoSizeCols();
                FlxProEntryReport[0, 0] = "SL.No";
                SW.SWRowHeaderNocomp(FlxProEntryReport);
                FlxProEntryReport.AutoSizeCols();
            }
            else
            {
                MessageBox.Show("No Records Found", SW.strCompanyName);
            }
        }

        private void FrmProductionEntryReport_Load(object sender, EventArgs e)
        {
            FlxProEntryReport.DataSource = null;
            SW.SWCntrlsClear(this);
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxProEntryReport.Clear();
            FlxProEntryReport.Rows.Count = 1;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("FG");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("FG");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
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
                    Callsearch("FG");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Operator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Operator");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Operator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Machine");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RetItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("RetItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RetItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionEntryReports");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (DTP1.Text != "")
                {
                    if (DTP2.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP1.Text), "ToDate") == false)
                        {
                            DTP1.Text = "";
                            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (DTP2.Text != "")
                {
                    if (DTP1.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), "From Date") == false)
                        {
                            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            FlxProEntryReport.DataSource = null;
            SW.SWCntrlsClear(this);
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxProEntryReport.Clear();
            FlxProEntryReport.Rows.Count = 1;
            //FlxProEntryReport.Rows.Count = 2;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxProEntryReport.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxProEntryReport.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxProEntryReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
