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
    public partial class FrmRetDcGrnReport : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmRetDcGrnReport()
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
                        string str = "select distinct a.LocationCode,b.LocationName from ViwRetDcGrnRpt a,Tbl_Location b where a.LocationCode=b.LocationCode and a.DcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Party":
                        if (TxtLocationCode.Text != "")
                        {
                            string str1 = "select distinct SupplierCode,SupplierName from ViwRetDcGrnRpt where LocationCode='" + TxtLocationCode.Text + "' and DcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                            if (TxtDcNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "DcNo=" + "'" + TxtDcNo.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(str1, "Party", " SupplierCode", "SupplierName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
                        break;

                    case "Item":
                        if (TxtLocationCode.Text != "")
                        {
                            string str2 = "select distinct ItemCode,ItemName from ViwRetDcGrnRpt where LocationCode='" + TxtLocationCode.Text + "' and DcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                            if (TxtPartyName.Text != "")
                            {
                                str2 = str2 + "and" + " " + "SupplierName=" + "'" + TxtPartyName.Text + "'";
                            }
                            if (TxtDcNo.Text != "")
                            {
                                str2 = str2 + "and" + " " + "DcNo=" + "'" + TxtDcNo.Text + "'";
                            }
                            SW.SWComSearch(str2, "Item", " ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
                        break;

                    case "DC":
                        if (TxtLocationCode.Text != "")
                        {
                            string str3 = "select distinct DcNo,DcDate,ReffNo from ViwRetDcGrnRpt where LocationCode='" + TxtLocationCode.Text + "' and DcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                            if (TxtPartyName.Text != "")
                            {
                                str3 = str3 + "and" + " " + "SupplierName=" + "'" + TxtPartyName.Text + "'";
                            }
                            if (TxtItemCode.Text != "")
                            {
                                str3 = str3 + "and" + " " + "ItemCode=" + "'" + TxtItemCode.Text + "'";
                            }
                            SW.SWComSearch(str3, "DC", " DcNo", "DcDate", this, "where", "DC No", "DC Date", "Asc", "ReffNo", "Returnable DC No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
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

                    case "Party":
                        TxtPartyName.Text = FrmView.ListSubVar;
                        break;

                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        break;

                    case "DC":
                        TxtDcNo.Text = FrmView.listvar;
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
                GrdInv.Cols.Count = 13;
                GrdInv.Rows.Count = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectRetDcGrnRpt(TxtLocationCode.Text, TxtPartyName.Text, TxtItemCode.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "Process", TxtDcNo.Text);

                if (dtM.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    GrdInv.Tree.Column = 0;

                    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    GrdInv[0, 0] = "DC No";
                    GrdInv[0, 1] = "DC Date";
                    GrdInv[0, 2] = "Party Code";
                    GrdInv[0, 3] = "Party Name";
                    GrdInv[0, 4] = "Item Code";
                    GrdInv[0, 5] = "Item Name";
                    GrdInv[0, 6] = "DC Qty";
                    GrdInv[0, 7] = "UOM";
                    GrdInv[0, 8] = "GRN No";
                    GrdInv[0, 9] = "GRN Date";
                    GrdInv[0, 10] = "Returnable DC No";
                    GrdInv[0, 11] = "GRN Qty";
                    GrdInv[0, 12] = "Pending Qty";

                    int j = 0;
                    for (int i = 1; i <= dtM.Rows.Count; i++)
                    {
                        GrdInv.Rows.Add();
                        GrdInv[i, 0] = dtM.Rows[j]["DcNo"].ToString();
                        GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["DcDate"]).ToString("dd/MM/yyyy");
                        GrdInv[i, 2] = dtM.Rows[j]["SupplierCode"].ToString();
                        GrdInv[i, 3] = dtM.Rows[j]["SupplierName"].ToString();
                        GrdInv[i, 4] = dtM.Rows[j]["ItemCode"].ToString();
                        GrdInv[i, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dtM.Rows[j]["ItemCode"].ToString());
                        GrdInv[i, 6] = dtM.Rows[j]["Qty"];
                        GrdInv[i, 7] = dtM.Rows[j]["Uom"].ToString();
                        GrdInv[i, 8] = dtM.Rows[j]["GrnNo"].ToString();
                        if (Convert.ToString(dtM.Rows[j]["GrnNo"]) == "")
                        {
                            GrdInv[i, 9] = "";
                        }
                        else
                        {
                            GrdInv[i, 9] = Convert.ToDateTime(dtM.Rows[j]["GrnDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdInv[i, 10] = SW.SWGet_Name("ReffNo", "Tbl_RetGrnHd", "GrnNo", dtM.Rows[j]["GrnNo"].ToString());
                        if (Convert.ToDouble(dtM.Rows[j]["ReceivedQty"]) == 0.00)
                        {
                            GrdInv[i, 11] = "";
                        }
                        else
                        {
                            GrdInv[i, 11] = dtM.Rows[j]["ReceivedQty"];
                        }
                        GrdInv[i, 12] = dtM.Rows[j]["PendingQty"];
                        if (Convert.ToDouble(dtM.Rows[j]["PendingQty"]) > 0)
                        {
                            C1.Win.C1FlexGrid.CellStyle rs = this.GrdInv.Styles.Add("RowColor");
                            rs.BackColor = Color.LightBlue;
                            GrdInv.Rows[i].Style = rs;
                        }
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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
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
            //SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
           // SW1.CheckDate(TxtFrom, TxtTo);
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
            //SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            //if (TxtTo.Text != "")
            //{
            //    if (SW1.ValidateLeafYear(TxtTo) == false)
            //    {
            //        SW1.CheckDate(TxtFrom, TxtTo);
            //    }

            //    else
            //    {
            //        MessageBox.Show("Invalidate Date");
            //        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //    }
            //}
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            // SW1.CheckDate(TxtFrom, TxtTo);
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
            TxtItemCode.Clear();
            TxtPartyName.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            GrdInv.Cols.Count = 13;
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

        private void FrmRetDcGrnReport_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "MainLoc", "1");
            //TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "MainLoc", "1");
        }

        private void FrmRetDcGrnReport_FormClosing(object sender, FormClosingEventArgs e)
        {
        //    e.Cancel = true;
        //    SW.SWCallSave(this, "EXIT");
        //    SW.SWFormButtonStatus(this, "Exit");
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }

        }

        private void TxtPartyName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Party");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
            FrmV.Show(this);
        }

        private void TxtPartyName_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtPartyName_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Party");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
            FrmV.Show(this);
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDcNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DC");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
            FrmV.Show(this);
        }

        private void TxtDcNo_Enter(object sender, EventArgs e)
        {
            lbldchelp.Visible = true;
        }

        private void TxtDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("DC");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DC");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetDcGrnRpt");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDcNo_Leave(object sender, EventArgs e)
        {
            lbldchelp.Visible = false;
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }
    }
}
