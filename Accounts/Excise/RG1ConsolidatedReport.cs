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
    public partial class RG1ConsolidatedReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();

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
        public RG1ConsolidatedReport()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    DataTable DtData1 = new DataTable();
                    DataRow DRow1 = null;
                    DtData1.Columns.Add(new DataColumn("Category", typeof(string)));

                    string[] miList1 = ChkListCat.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();

                    for (int i = 0; i < miList1.Length; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["Category"] = miList1[i].ToString();
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    if (miList1.Length > 0)
                    {
                        BtnProcess.Enabled = false;
                        LoadReport();
                        BtnProcess.Enabled = true;

                    }
                    else
                    {
                        MessageBox.Show("Please Specify Atleast One Category");
                    }
                }
            }
            catch (Exception ex)
            {
                BtnProcess.Enabled = true;
                MessageBox.Show(""+ex);
            }
        }

        private void LoadReport()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectRG1ConsolidatedReport("ProcessState", TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, DtAllocate1);
           // Dt1 = BL.SelectRG1ConsolidatedReport("ProcessMrp", TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, DtAllocate1);
            //Dt2 = BL.SelectRG1ConsolidatedReport("ProcessExcise", TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCode.Text, DtAllocate1);
            GrdRG1.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
               
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    GrdRG1.Rows.Add();
                    GrdRG1.Rows[i + 1][1] = Dt.Rows[i]["SubGroupName"].ToString();
                    GrdRG1.Rows[i + 1][2] = Dt.Rows[i]["ExciseDuty"].ToString();
                    GrdRG1.Rows[i + 1][3] = Dt.Rows[i]["ProductCode"].ToString();
                    GrdRG1.Rows[i + 1][4] = Dt.Rows[i]["ItemName"].ToString();
                    GrdRG1.Rows[i + 1][5] = Dt.Rows[i]["UOM"].ToString();
                    GrdRG1.Rows[i + 1][6] = Dt.Rows[i]["OpeningQty"].ToString();
                    GrdRG1.Rows[i + 1][7] = Dt.Rows[i]["MFGQty"].ToString();
                    GrdRG1.Rows[i + 1][8] = Dt.Rows[i]["Outward"].ToString();
                    GrdRG1.Rows[i + 1][9] = Dt.Rows[i]["ClosingQty"].ToString();
          
                }
                SW.SWRowHeaderNocomp(GrdRG1);
                GrdRG1.AutoSizeCols();
                GrdRG1.Subtotal(AggregateEnum.Sum, 0, -1, 6, "OpeningQty");
                GrdRG1.Subtotal(AggregateEnum.Sum, 0, -1, 7, "MFGQty");
                GrdRG1.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Outward");
                GrdRG1.Subtotal(AggregateEnum.Sum, 0, -1, 9, "ClosingQty");
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            DefaultValue();       
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdRG1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdRG1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdRG1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
           
        }
        private void CmbProduct()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectTurnoverReport("CmbProduct", "", "", "", "",DtAllocate,DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                ChkListCat.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCat.Items.Add(dt45.Rows[i]["SubGroupName"].ToString());
                }
            }
        }

        private void TradeReport_Load(object sender, EventArgs e)
        {
            DefaultValue();        
        }

        private void DefaultValue()
        {
            CmbProduct();
            for (int i = 0; i < ChkListCat.Items.Count; i++)
            {
                ChkListCat.SetItemChecked(i, true);
            }
            ChkCatAll.Checked = true;
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdRG1.Rows.Count = 1;
        }

        private void ChkCatAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCatAll.Checked == true)
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListCat.Items.Count; i++)
                {
                    ChkListCat.SetItemChecked(i, false);
                }
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            if (DTP6.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (SW.ValidateLeafYear(TxtFrom) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                }
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TurnOverReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("servicecallSearchjobcard", "RG1Reportlocation", "Location", "", "", "", "", "", "", "", "", "");
                    break;

                case "ItemCode":
                    SW.SWComSearch("servicecallSearchjobcard", "RG1ReportItemCode", "ItemCode", "", "", "", "", "", "", "", "", "");
                    break;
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

                case "ItemCode":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtItemName.Text = FrmViewNew.ListSubVar;
                    break;

            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RG1ConsolidatedReport");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }
       
    }
}
