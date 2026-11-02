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
    public partial class FrmJobCardWiseStockRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmJobCardWiseStockRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        string str = "select distinct LocationCode,LocationName from Tbl_Location";
                        SW.SWComSearch(str, "Location", " LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCard":
                        string str1 = "select distinct a.JobCardNo,b.ItemCode,b.ItemName,a.JobCardQty,b.CustCode from Tbl_JobCard a,ViwJobCard b where 1=1";
                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "JobCard", " a.JobCardNo", "b.ItemCode", this, "where", "a.JobCard No", "b.Item Code", "Asc", "b.ItemName", "b.Item Name", "a.JobCardQty", "a.JobCardQty", "b.CustCode", "b.Cust Code", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        string str2 = "select distinct b.RetItemCode,b.RetItemName,c.CustomerPartNo from ViwJobCard a,Tbl_FlowProcessDt b,viwitemAlldetails c where a.SubItemCode=b.ItemCode and b.RetItemCode=c.ItemCode ";
                        if (TxtJobCardNo.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        SW.SWComSearch(str2, "Item", " b.RetItemCode", "b.RetItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void LoadReport1()
        {
            try
            {
                string Pending;
                GrdInv.Cols.Count = 5;
                GrdInv.Rows.Count = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectJobcardWiseStock("Process", TxtJobCardNo.Text, TxtItemCode.Text);

                if (dtM.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;

                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "JobCard No";
                    GrdInv[0, 1] = "Item Code";
                    GrdInv[0, 2] = "Item Name";
                    GrdInv[0, 3] = "Stock Qty";
                    GrdInv[0, 4] = "UOM";

                    int j = 0;
                    for (int i = 1; i <= dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows.Add();
                        GrdInv[i, 0] = dtM.Rows[j]["SubAssJobCardNo"].ToString();
                        GrdInv[i, 1] = dtM.Rows[j]["RetItemCode"].ToString();
                        GrdInv[i, 2] = dtM.Rows[j]["RetItemName"].ToString();
                        Pending = Convert.ToString(dtM.Rows[j]["Location"].ToString());
                        if (Pending == "Inhouse")
                        {
                            GrdInv[i, 3] = Convert.ToDouble(SW.SWGet_SumQtyThree("Quantity", "Tbl_PartStock", "LocationCode", TxtLocationCode.Text, "JobCardNo", dtM.Rows[j]["SubAssJobCardNo"].ToString(), "ItemCode", dtM.Rows[j]["RetItemCode"].ToString()));
                        }
                        else
                        {
                            GrdInv[i, 3] = Convert.ToDouble(SW.SWGet_SumQtyThree("Qty", "Tbl_SCStock", "LocationCode", TxtLocationCode.Text, "JobCardNo", dtM.Rows[j]["SubAssJobCardNo"].ToString(), "ItemCode", dtM.Rows[j]["RetItemCode"].ToString()));
                        }
                        GrdInv[i, 4] = SW.SWGet_Name("Uom", "Tbl_PartStock", "ItemCode", dtM.Rows[j]["RetItemCode"].ToString());
                        j++;
                    }
                    GrdInv.AutoSizeCols();
                    GrdInv.Rows[0].AllowMerging = true;
                    GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                LoadReport1();
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblLocHelp.Visible = false;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblLocHelp.Visible = true;
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW1.ValidateLeafYear(TxtTo) == false)
                {
                    SW1.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtJobCardNo.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            GrdInv.Cols.Count = 5;
            GrdInv.Rows.Count = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdInv.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdInv.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void FrmJobCardWiseStockRpt_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationCode", "1");
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationName", "1");
        }

        private void FrmJobCardWiseStockRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            //e.Cancel = true;
            //SW.SWCallSave(this, "EXIT");
            //SW.SWFormButtonStatus(this, "Exit");
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }

        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            lbljobhelp.Visible = true;
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            lbljobhelp.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobWiseStockRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Select Location");
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
    }
}
