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
    public partial class FrmMinStockAlertRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmMinStockAlertRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdCaliEntryAlert.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdCaliEntryAlert.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdCaliEntryAlert.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdCaliEntryAlert.Rows.Count = 1;
            TxtItemCode.Clear();
            TxtItemName.Clear();
            CmbSubType.Text = "Minimum";
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Item":
                    SW.SWComSearch("Select Distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd where MinStockQty>0 and MaxStockQty>0", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Item":
                    TxtItemCode.Text = FrmView.listvar;
                    TxtItemName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Fill();
            Fill1();
        }

        private void Fill()
        {
            if (TxtItemCode.Text == "")
            {
                GrdCaliEntryAlert.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.SelectMinimumStkAlertRpt("Fill", CmbSubType.Text, "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCaliEntryAlert.Rows.Add();
                        GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerpartNo"].ToString();
                        GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["MinStockQty"].ToString();
                        GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["MaxStockQty"].ToString();
                        GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["Quantity"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
                }
            }
        }

        private void Fill1()
        {
            if (TxtItemCode.Text != "")
            {
                GrdCaliEntryAlert.Rows.Count = 1;
                DataSet DS = new DataSet();
                DS = BL.SelectMinimumStkAlertRpt("Fill1", CmbSubType.Text, TxtItemCode.Text);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCaliEntryAlert.Rows.Add();
                        GrdCaliEntryAlert[i + 1, 1] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdCaliEntryAlert[i + 1, 2] = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        GrdCaliEntryAlert[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerpartNo"].ToString();
                        GrdCaliEntryAlert[i + 1, 4] = DS.Tables[0].Rows[i]["MinStockQty"].ToString();
                        GrdCaliEntryAlert[i + 1, 5] = DS.Tables[0].Rows[i]["MaxStockQty"].ToString();
                        GrdCaliEntryAlert[i + 1, 6] = DS.Tables[0].Rows[i]["Quantity"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdCaliEntryAlert);
                }
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MinStockRpt");
            FrmV.Show(this);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MinStockRpt");
                FrmV.Show(this);

            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MinStockRpt");
                FrmV.Show(this);
                e.Handled = true;

            }
            e.Handled = true;
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void FrmMinStockAlertRpt_Load(object sender, EventArgs e)
        {
            CmbSubType.Text = "Minimum";
        }
    }
}
