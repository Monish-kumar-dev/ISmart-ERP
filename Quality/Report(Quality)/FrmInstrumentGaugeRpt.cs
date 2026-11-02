using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using C1.Win.C1FlexGrid;
using System.Windows.Forms;
using System.IO;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmInstrumentGaugeRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        String ErrorResult;
        DataTable dt = new DataTable();
        public FrmInstrumentGaugeRpt()
        {
            InitializeComponent();
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Instrument":

                    SW.SWComSearch("ItemMasterCallsearch", "Instrument", "Instrument", "", "", "", "", "", "", "", "", "");

                    break;
                case "Gauge":
                    SW.SWComSearch("ItemMasterCallsearch", "Gauge", "Gauge", "", "", "", "", "", "", "", "", "");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Instrument":
                    txtinstrumentcode.Text = FrmViewNew.listvar;
                    txtinstrumentname.Text = FrmViewNew.ListSubVar;
                    break;
                case "Gauge":
                    txtinstrumentcode.Text = FrmViewNew.listvar;
                    txtinstrumentname.Text = FrmViewNew.ListSubVar;
                    break;



            }
        }

        private void CmbScheduleType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbScheduleType.Text == "Instrument")
            {
                Lblinsgauge.Text = "Instrument Code";
                txtinstrumentcode.Clear();
                txtinstrumentname.Clear();

            }
            else if (CmbScheduleType.Text == "Gauge")
            {
                Lblinsgauge.Text = "Gauge Code";
                txtinstrumentcode.Clear();
                txtinstrumentname.Clear();
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                Grdinsgaugerpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = Grdinsgaugerpt.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            Grdinsgaugerpt.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        public void LoadReport()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectInspectionGauge(CmbScheduleType.Text, txtinstrumentcode.Text, MdlAuto.StrAccYear);
            Grdinsgaugerpt.Rows.Count = 2;
            Grdinsgaugerpt.Rows.Fixed = 2;
            Grdinsgaugerpt.Cols.Count = 15;
            if (dt.Rows.Count > 0)
            {
                if (CmbScheduleType.Text == "Instrument")
                {
                    Grdinsgaugerpt[1, 0] = "SL No.";
                    Grdinsgaugerpt[1, 1] = "Instrument Code";
                    Grdinsgaugerpt[1, 2] = "Instrument Name";
                    Grdinsgaugerpt[1, 3] = "Item Code";
                    Grdinsgaugerpt[1, 4] = "Range";
                    Grdinsgaugerpt[1, 5] = "CardNo";
                    Grdinsgaugerpt[1, 6] = "IsStandard";
                    Grdinsgaugerpt[1, 7] = "LeastCount";
                    Grdinsgaugerpt[1, 8] = "CaliFrqNo";
                    Grdinsgaugerpt[1, 9] = "CaliFrqType";
                    // GridnonreturnableR1t[0, 10] = "EntryDate";
                    Grdinsgaugerpt[1, 10] = "Make";
                    Grdinsgaugerpt[1, 11] = "Location";
                    Grdinsgaugerpt[1, 12] = "CalibrationLab";
                    Grdinsgaugerpt[1, 13] = "Reject";


                    Grdinsgaugerpt.Cols[1].Width = 150;
                    Grdinsgaugerpt.Cols[2].Width = 150;
                    Grdinsgaugerpt.Cols[3].Width = 75;
                    Grdinsgaugerpt.Cols[4].Width = 100;
                    Grdinsgaugerpt.Cols[5].Width = 150;
                    Grdinsgaugerpt.Cols[6].Width = 225;
                    Grdinsgaugerpt.Cols[7].Width = 80;
                    Grdinsgaugerpt.Cols[8].Width = 125;
                    Grdinsgaugerpt.Cols[9].Width = 125;
                    Grdinsgaugerpt.Cols[10].Width = 100;
                    Grdinsgaugerpt.Cols[11].Width = 150;
                    Grdinsgaugerpt.Cols[12].Width = 125;
                    Grdinsgaugerpt.Cols[13].Width = 130;

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {



                        Grdinsgaugerpt.Rows.Add();
                        Grdinsgaugerpt[i + 2, 0] = i + 1;
                        Grdinsgaugerpt[i + 2, 1] = dt.Rows[i]["InstrumentCode"].ToString();
                        Grdinsgaugerpt[i + 2, 2] = dt.Rows[i]["InstrumentName"].ToString();
                        Grdinsgaugerpt[i + 2, 3] = dt.Rows[i]["ItemCode"].ToString();
                        Grdinsgaugerpt[i + 2, 4] = dt.Rows[i]["Range"].ToString();
                        Grdinsgaugerpt[i + 2, 5] = dt.Rows[i]["CardNo"].ToString();
                        Grdinsgaugerpt[i + 2, 6] = dt.Rows[i]["IsStandard"].ToString();
                        Grdinsgaugerpt[i + 2, 7] = dt.Rows[i]["LeastCount"].ToString();
                        Grdinsgaugerpt[i + 2, 8] = dt.Rows[i]["CaliFrqNo"].ToString();
                        Grdinsgaugerpt[i + 2, 9] = dt.Rows[i]["CaliFrqType"].ToString();
                        Grdinsgaugerpt[i + 2, 10] = dt.Rows[i]["Make"].ToString();
                        Grdinsgaugerpt[i + 2, 11] = dt.Rows[i]["Location"].ToString();
                        Grdinsgaugerpt[i + 2, 12] = dt.Rows[i]["CalibrationLab"].ToString();
                        Grdinsgaugerpt[i + 2, 13] = dt.Rows[i]["Reject"].ToString();
                    }
                    //SW.SWRowHeaderNocomp(Grdinsgaugerpt);
                    Grdinsgaugerpt.AutoSizeCols();
                    Grdinsgaugerpt.Rows.Add();
                }
                else if (CmbScheduleType.Text == "Gauge")
                {
                    Grdinsgaugerpt[1, 0] = "SL No.";
                    Grdinsgaugerpt[1, 1] = "Gauge Code";
                    Grdinsgaugerpt[1, 2] = "Gauge Name";
                    Grdinsgaugerpt[1, 3] = "Item Code";
                    Grdinsgaugerpt[1, 4] = "Specification";
                    Grdinsgaugerpt[1, 5] = "CardNo";
                    Grdinsgaugerpt[1, 6] = "Accept Go";
                    Grdinsgaugerpt[1, 7] = "No Go";
                    Grdinsgaugerpt[1, 8] = "CaliFrqNo";
                    Grdinsgaugerpt[1, 9] = "CaliFrqType";
                    // GridnonreturnableR1t[0, 10] = "EntryDate";
                    Grdinsgaugerpt[1, 10] = "Make";
                    Grdinsgaugerpt[1, 11] = "Location";
                    Grdinsgaugerpt[1, 12] = "TypeUsage";
                    Grdinsgaugerpt[1, 13] = "CalibrationLab";
                    Grdinsgaugerpt[1, 14] = "Reject";

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        Grdinsgaugerpt.Rows.Add();
                        Grdinsgaugerpt[i + 2, 0] = i + 1;
                        Grdinsgaugerpt[i + 2, 1] = dt.Rows[i]["GaugeCode"].ToString();
                        Grdinsgaugerpt[i + 2, 2] = dt.Rows[i]["GaugeName"].ToString();
                        Grdinsgaugerpt[i + 2, 3] = dt.Rows[i]["ItemCode"].ToString();
                        Grdinsgaugerpt[i + 2, 4] = dt.Rows[i]["Specification"].ToString();
                        Grdinsgaugerpt[i + 2, 5] = dt.Rows[i]["CardNo"].ToString();
                        Grdinsgaugerpt[i + 2, 6] = dt.Rows[i]["AcceptGo"].ToString();
                        Grdinsgaugerpt[i + 2, 7] = dt.Rows[i]["NoGo"].ToString();
                        Grdinsgaugerpt[i + 2, 8] = dt.Rows[i]["CaliFrqNo"].ToString();
                        Grdinsgaugerpt[i + 2, 9] = dt.Rows[i]["CaliFrqType"].ToString();
                        Grdinsgaugerpt[i + 2, 10] = dt.Rows[i]["Make"].ToString();
                        Grdinsgaugerpt[i + 2, 11] = dt.Rows[i]["Location"].ToString();
                        Grdinsgaugerpt[i + 2, 12] = dt.Rows[i]["TypeUsage"].ToString();
                        Grdinsgaugerpt[i + 2, 13] = dt.Rows[i]["CalibrationLab"].ToString();
                        Grdinsgaugerpt[i + 2, 14] = dt.Rows[i]["Reject"].ToString();
                    }
                    //SW.SWRowHeaderNocomp(Grdinsgaugerpt);
                    Grdinsgaugerpt.AutoSizeCols();
                    Grdinsgaugerpt.Rows.Add();

                }
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            LoadReport();
           
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            txtinstrumentcode.Clear();
            txtinstrumentname.Clear();
            Grdinsgaugerpt.Rows.Count = 1;
        }

        private void txtinstrumentcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               if (CmbScheduleType .Text == "Instrument")
                {
                Callsearch("Instrument");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                FrmV.ShowDialog(this);
                }
                else if (CmbScheduleType.Text == "Gauge")
                {
                    Callsearch("Gauge");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                    FrmV.ShowDialog(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtinstrumentcode_KeyDown(object sender, KeyEventArgs e)
        {
            int KeyDown = (int)Keys.F1;
            if ((int)e.KeyCode == KeyDown)
            {
                if (CmbScheduleType.Text == "Instrument")
                {
                    Callsearch("Instrument");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScheduleType.Text == "Gauge")
                {
                    Callsearch("Gauge");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void txtinstrumentcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbScheduleType.Text == "Instrument")
                    {
                        Callsearch("Instrument");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScheduleType.Text == "Gauge")
                    {
                        Callsearch("Gauge");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InstrumentGaugerpt");
                        FrmV.ShowDialog(this);
                    }
                }
          
            else
            {
                e.Handled = true;
            }
        }

        private void FrmInstrumentGaugeRpt_Load(object sender, EventArgs e)
        {
            CmbScheduleType.Text = "Instrument";
        }
    }
}
