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
    public partial class FrmPartConvertionSummaryRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmPartConvertionSummaryRpt()
        {
            InitializeComponent();
        }
        public void CallSearch(String _stropt)
        {
            try
            {
                switch (_stropt)
                {
                    case "Location":
                        SW.SWComSearch("PartCovertCallsearch", "PARTLOCATION", "Location", "", "", "", "", "", "", "", "", "");
                             break;
                    case "JobCard":
                             SW.SWComSearch("PartCovertCallsearch", "PARTJobcard", "JobCard", TxtLocationCode.Text, TxtItem.Text, TxtContJobcard.Text, TxtContItem.Text, DPT1.Text, DTP2.Text, "", "", "");
                             break;
                    case "ItemCode":
                             SW.SWComSearch("PartCovertCallsearch", "PARTITem", "ItemCode", TxtLocationCode.Text, TxtJobcard.Text, TxtContJobcard.Text, TxtContItem.Text, DPT1.Text, DTP2.Text, "", "", "");
                             break;
                    case "ContJobcard":
                             SW.SWComSearch("PartCovertCallsearch", "PARTContJobCard", "ContJobcard", TxtLocationCode.Text, TxtJobcard.Text, TxtItem.Text, TxtContItem.Text, DPT1.Text, DTP2.Text, "", "", "");
                             break;
                    case "ContItemCode":
                             SW.SWComSearch("PartCovertCallsearch", "PARTContItem", "ContItemCode", TxtLocationCode.Text, TxtJobcard.Text, TxtItem.Text, TxtContJobcard.Text, DPT1.Text, DTP2.Text, "", "", "");
                             break;
                }
            }
            catch
            {
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;
                case "JobCard":
                    TxtJobcard.Text = FrmViewNew.listvar;
                    break;
                case "ItemCode":
                    TxtItem.Text = FrmViewNew.listvar;
                    break;
                case "ContJobcard":
                    TxtContJobcard.Text = FrmViewNew.listvar;
                    break;
                case "ContItemCode":
                    TxtContItem.Text = FrmViewNew.listvar;
                    break;


            }
        }

        private void TxtLocationName_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            CallSearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);

        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);

        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
                e.Handled = true;
            }

        }

        private void TxtJobcard_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("JobCard");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);
        }

        private void TxtJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("JobCard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("JobCard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItem_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);
        }

        private void TxtItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtContJobcard_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("ContJobcard");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);
        }

        private void TxtContJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("ContJobcard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtContJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("ContJobcard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtContItem_DoubleClick(object sender, EventArgs e)
        {
            CallSearch("ContItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
            FrmV.Show(this);
        }

        private void TxtContItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                CallSearch("ContItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtContItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                CallSearch("ContItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartContReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
          
            if (TxtLocationName.Text != "")
            {
                GridPartConvert.DataSource = null;
                DataTable dt = new DataTable();
                dt = BL.PartConvertionReport(TxtLocationCode.Text, TxtJobcard.Text, TxtItem.Text, TxtContJobcard.Text, TxtContItem.Text, DPT1.Text, "BtnProcess", DTP2.Text);
                if (dt.Rows.Count > 0)
                {
                    GridPartConvert.DataSource = dt;
                }
               
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }




        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            GridPartConvert.DataSource = null;
            GridPartConvert.Rows = 1;
            TxtJobcard.Clear();
            TxtItem.Clear();
            TxtContJobcard.Clear();
            TxtContItem.Clear();
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridPartConvert.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridPartConvert.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridPartConvert.PrintGrid("Part Convertion Summary Report",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }
    }

}
