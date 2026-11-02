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
    public partial class FrmSCDCPendingReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmSCDCPendingReport()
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
                        string str = "select distinct a.LocationCode,b.LocationName from ViwScDcPndRpt a,Tbl_Location b where a.LocationCode=b.LocationCode and a.JobCardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtJobCardNo.Text != "")
                        {
                            str = str + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        if (TxtProdCode.Text != "")
                        {
                            str = str + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }
                        SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCard":
                        string str2 = "select distinct a.JobCardNo,a.JobCardDate from ViwScDcPndRpt a where a.JobCardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtProdCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "JobCard", " a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        string str3 = "select distinct a.ItemCode,a.ItemName,b.CustomerPartNo from ViwScDcPndRpt a,ViwItemAllDetails b where a.ItemCode=b.ItemCode and a.JobCardDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (TxtLocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtJobCardNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        SW.SWComSearch(str3, "Item", " a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "Item":
                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCard":
                        TxtJobCardNo.Text = FrmView.listvar;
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
                GrdInv.Cols = 6;
                GrdInv.Rows = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectSCDCPndRpt(TxtLocationCode.Text, TxtJobCardNo.Text, "", TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Process");

                double TotalQty = 0.00;
                if (dtM.Rows.Count > 0)
                {
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //set merging, dragging and freezing permissions
                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "JobCard No";
                    GrdInv[0, 1] = "JobCard Date";
                    GrdInv[0, 2] = "Item Code";
                    GrdInv[0, 3] = "Customer PartNo";
                    GrdInv[0, 4] = "Item Name";
                    GrdInv[0, 5] = "Pending Qty";

                    //GrdInv.OutlineCol = 0;
                    GrdInv.set_ColWidth(0, 200);
                    GrdInv.set_ColWidth(1, 100);
                    GrdInv.set_ColWidth(2, 150);
                    GrdInv.set_ColWidth(3, 150);
                    GrdInv.set_ColWidth(4, 250);
                    GrdInv.set_ColWidth(5, 100);

                    int j = 0;
                    for (int i = 0; i < dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows = GrdInv.Rows + 1;
                        GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["JobCardNo"].ToString();
                        GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                        GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["ItemCode"].ToString();
                        string ItemCode = SW.SWGet_Name("SubItemCode", "ViwJobCard", "SubAssJobCardNo", dtM.Rows[i]["JobCardNo"].ToString());
                        GrdInv[GrdInv.Rows - 1, 3] = SW.SWGet_Name("CustomerPartNo", "ViwItemAllDetails", "ItemCode", ItemCode);
                        GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["ItemName"].ToString();
                        GrdInv[GrdInv.Rows - 1, 5] = dtM.Rows[i]["Quantity"].ToString();
                        TotalQty = TotalQty + Convert.ToDouble(dtM.Rows[i]["Quantity"].ToString());
                        j++;
                    }
                    GrdInv.Rows = GrdInv.Rows + 1;
                    GrdInv[GrdInv.Rows - 1, 0] = "TOTAL";
                    GrdInv[GrdInv.Rows - 1, 5] = TotalQty.ToString();
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, true);
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.CadetBlue);
                    GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdInv.Rows - 1, 0, GrdInv.Rows - 1, GrdInv.Cols - 1, Color.Black);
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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblLocHelp.Visible = true;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblLocHelp.Visible = false;
        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
            FrmV.Show(this);
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtProdCode_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtProdCode_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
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
           // SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            //SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
          //  SW1.CheckDate(TxtFrom, TxtTo);
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFrom);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }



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
            //SW1.CheckDate(TxtFrom, TxtTo);
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTo);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtJobCardNo.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            GrdInv.Rows = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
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

        private void FrmSCDCPendingReport_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void FrmSCDCPendingReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("JobCard");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
            FrmV.Show(this);
        }

        private void TxtJobCardNo_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtJobCardNo_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("JobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCDCPndRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }    
    }
}
