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
    public partial class FrmTentativeSchRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();

        public FrmTentativeSchRpt()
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

        private void Txtyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(Txtyear, e);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "TENTATIVELOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;

                    case "CustomerCode":
                        SW.SWComSearch("MarketingCallsearch", "TENTATIVECUSTCODE", "CustomerCode", TxtLocCode.Text, TxtPartCode.Text, Txtyear.Text, CmbMonth.Text, "", "", "", "", "");
                        break;

                    case "PartCode":
                        SW.SWComSearch("MarketingCallsearch", "TENTATIVEPARTCODE", "PartCode", TxtLocCode.Text, TxtCustCode.Text, Txtyear.Text, CmbMonth.Text, "", "", "", "", "");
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

                    case "CustomerCode":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "PartCode":
                        TxtPartCode.Text = FrmViewNew.listvar;
                        TxtPartName.Text = FrmViewNew.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                Callsearch("CustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
                FrmV.Show(this);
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
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                Callsearch("PartCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TentativeSchRpt");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Kindly Please Select the Location Code !", SW.strCompanyName);
                    TxtLocCode.Focus();
                    return;
                }
                else
                {
                    DataTable dt = new DataTable();

                    dt = BL.SelectTentative(TxtLocCode.Text, TxtCustCode.Text, TxtPartCode.Text, Txtyear.Text, CmbMonth.Text, "Process");

                    if (dt.Rows.Count > 0)
                    {
                        GridTentative.DataSource = dt;
                        SW.SWRowHeaderNocomp(GridTentative);
                        GridTentative.AutoSizeCols();
                    }
                    else
                    {
                        GridTentative.DataSource = null;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRfs_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GridTentative.DataSource = null;
            CmbMonth.SelectedIndex = -1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridTentative.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrnt_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridTentative.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridTentative.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }
    }
}
