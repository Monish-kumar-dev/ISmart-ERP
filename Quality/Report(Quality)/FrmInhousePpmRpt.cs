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
    public partial class FrmInhousePpmRpt : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        String ItemCode = "";
        String PartyCode = "";

        public FrmInhousePpmRpt()
        {
            InitializeComponent();
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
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
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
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

        private void TxtPartCo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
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

        private void TxtPartCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InhousePpmRpt");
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

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("PurchaseCallsearch", "INHOUSEPPMLOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                 
                    case "ItemCode":
                        SW.SWComSearch("PurchaseCallsearch", "INHOUSEPPMITEM", "ItemCode", TxtLocCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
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
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ItemCode":
                        TxtPartCo.Text = FrmViewNew.listvar;
                        TxtPartName.Text = FrmViewNew.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmInhousePpmRpt_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    }
                }
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void BtnExportTo_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridInhouse.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridInhouse.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridInhouse.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GridInhouse.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport();
        }

        public void LoadReport()
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly please select the Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }

                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();

                dt = Bl.SubScdcNewReport(TxtLocCode.Text, TxtPartCo.Text, "", TxtFrom.Text, TxtTo.Text, "InhousePPM", "");

                if (dt.Rows.Count > 0)
                {
                    GridInhouse.DataSource = null;
                    GridInhouse.DataSource = dt;
                }
                else
                {
                    GridInhouse.DataSource = null;
                }
                SW.SWRowHeaderNocomp(GridInhouse);
                GridInhouse.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void GridInhouse_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridInhouse.RowSel > 0)
            {
                int selectedRow = GridInhouse.Row;
                int LastRow = GridInhouse.Rows.Count - 1;
                if (e.KeyCode == Keys.Enter)
                {
                    if (LastRow != selectedRow)
                    {
                        ItemCode = Convert.ToString(GridInhouse[selectedRow, 1]);
                    }
                    Process1(PartyCode, ItemCode);
                }
                else if (e.KeyCode == Keys.Back)
                {
                    LoadReport();
                }
            }
        }

        public void Process1(String PartyCode, String ItemCode)
        {
            try
            {
               

                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();
                DataTable dt2 = new DataTable();

                dt = Bl.SubScdcNewReport(TxtLocCode.Text, ItemCode, ItemCode, TxtFrom.Text, TxtTo.Text, "InhousePPMInner", ItemCode);

                
                GridInhouse.DataSource = null;
                C1.Win.C1FlexGrid.CellStyle cc1 = this.GridInhouse.Styles.Add("ColumnColor1");
                cc1.BackColor = Color.Turquoise;
                this.GridInhouse.Rows[GridInhouse.Rows.Count - 1].Style = this.GridInhouse.Styles["ColumnColor1"];

                if (dt.Rows.Count > 0)
                {
                    GridInhouse.DataSource = null;
                    GridInhouse.DataSource = dt;
                }
                else
                {
                    GridInhouse.DataSource = null;
                }

                SW.SWRowHeaderNocomp(GridInhouse);
                GridInhouse.AutoSizeCols();
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
