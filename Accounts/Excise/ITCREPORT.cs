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
using ClosedXML.Excel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop;
using Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class ITCREPORT : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        public ITCREPORT()
        {
            InitializeComponent();
        }

        private void GrdInv_Click(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void TxtGrnNo_TextChanged(object sender, EventArgs e)
        {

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
            TxtGrnNo.Clear();
            GrdTable4.DataSource = null;
            GrdTable5.DataSource = null;
            GrdTableA.DataSource = null;
            GrdTable5C.DataSource = null;
            dt1.Rows.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

        }

        private void BtnPrnt_Click(object sender, EventArgs e)
        {
            PrintDocument pdc = GrdTable4.PrintParameters.PrintDocument;
            pdc.DefaultPageSettings.Landscape = true;
            Margins m = pdc.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTable4.PrintGrid("Subtotals", PrintGridFlags.ShowPreviewDialog | PrintGridFlags.ActualSize);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GrnNumber":

                        SW.SWComSearch("ITCCallSearch", "GRNNO", "GrnNumber", "", "", "", "", "", "", "", "", "");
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
                    case "GrnNumber":
                        TxtGrnNo.Text = FrmViewNew.listvar;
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
            try
            {
                Callsearch("GrnNumber");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ITCREPORT");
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
                        Callsearch("GrnNumber");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ITCREPORT");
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
                    Callsearch("GrnNumber");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ITCREPORT");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ITCREPORT_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtGrnNo.Clear();
            GrdTable4.DataSource = null;
            GrdTable5.DataSource = null;
            GrdTableA.DataSource = null;
            GrdTable5C.DataSource = null;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                LoadBindReport();
                GrdTable4.AutoSizeCols();
                GrdTable5.AutoSizeCols();
                GrdTableA.AutoSizeCols();
                GrdTable5C.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadBindReport()
        {
            DataSet DS = new DataSet();
            DS = BL.ITCReport(TxtGrnNo.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "Inward");
            GrdTable4.DataSource = null;
            System.Data.DataTable dt = new System.Data.DataTable();

            GrdTable4.DataSource = DS.Tables[0];
            dt1 = DS.Tables[0].Copy();
            GrdTable4.AutoSizeCols();
            //SW.SWRowHeaderNoComp(FlxGrdIn);
        }



    }
}
