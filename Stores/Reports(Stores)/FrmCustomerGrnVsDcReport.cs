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
    public partial class FrmCustomerGrnVsDcReport : Form
    {
        SWOTCommon SW = new SWOTCommon();

        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmCustomerGrnVsDcReport()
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
                        string str = "select distinct a.LocationCode,b.LocationName from ViwCustomerGrnReport a,Tbl_Location b where a.LocationCode=b.LocationCode and a.CustomerDcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(str, "Location", " a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SubContractor":
                        if (TxtLocationCode.Text != "")
                        {
                            string str1 = "select distinct CustomerCode,CustomerName from ViwCustomerGrnReport where LocationCode='" + TxtLocationCode.Text + "' and CustomerDcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                            if (TxtDCNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "CustomerDcNo=" + "'" + TxtDCNo.Text + "'";
                            }
                            SW.SWComSearch(str1, "SubContractor", " CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Select Location");
                        }
                        break;

                    case "DC":
                        if (TxtLocationCode.Text != "")
                        {
                            string str2 = "select distinct CustomerDcNo,CustomerDcDate from ViwCustomerGrnReport where LocationCode='" + TxtLocationCode.Text + "' and CustomerDcDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                            if (TxtSCName.Text != "")
                            {
                                str2 = str2 + "and" + " " + "CustomerCode=" + "'" + TxtSCName.Text + "'";
                            }
                            SW.SWComSearch(str2, "DC", " CustomerDcNo", "CustomerDcDate", this, "where", "DC No", "DC Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "SubContractor":
                        TxtSCName.Text = FrmView.listvar;
                        break;

                    case "DC":
                        TxtDCNo.Text = FrmView.listvar;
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
                GrdInv.DataSource = null;
                GrdInv.Rows.Count = 1;
                DataTable dtM = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();

                dtM = Bl.SelectCustomerReport(TxtLocationCode.Text, TxtSCName.Text, TxtDCNo.Text, MdlAuto.StrUserName, TxtFrom.Text, TxtTo.Text, "Detailed");

                if (dtM.Rows.Count > 0)
                {
                    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
                    GrdInv.DataSource = dtM;
                    GrdInv.AutoSizeCols();
                    //SW.SWRowHeaderNoComp(GrdInv);
                    for (int i = 0; i < GrdInv.Cols.Count - 4; i++)
                    {
                        GrdInv.Cols[i].AllowMerging = true;
                    }

                    //    GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    //    GrdInv.Tree.Style = TreeStyleFlags.CompleteLeaf;
                    //    GrdInv.Tree.Column = 0;

                    //    GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                    //    GrdInv.AllowDragging = AllowDraggingEnum.Both;
                    //    GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                    //    GrdInv[0, 0] = "Customer DC No";
                    //    GrdInv[0, 1] = "Customer DC Date";
                    //    GrdInv[0, 2] = "Customer Code";
                    //    GrdInv[0, 3] = "Customer Name";

                    //    GrdInv[0, 4] = "Item Code";
                    //    GrdInv[0, 5] = "Item Name";
                    //    GrdInv[0, 6] = "Customer Part No";
                    //    GrdInv[0, 7] = "Dc Qty";
                    //    GrdInv[0, 8] = "UOM";
                    //    GrdInv[0, 9] = "Dc No";
                    //    GrdInv[0, 10] = "Dc Date";
                    //    GrdInv[0, 11] = "Received Qty";
                    //    GrdInv[0, 12] = "Pending Qty";

                    //    int j = 0;
                    //    for (int i = 1; i <= dtM.Rows.Count; i++)
                    //    {
                    //        GrdInv.Rows.Add();
                    //        GrdInv[i, 0] = dtM.Rows[j]["CustomerDcNo"].ToString();
                    //        GrdInv[i, 1] = Convert.ToDateTime(dtM.Rows[j]["CustomerDcDate"]).ToString("dd/MM/yyyy");
                    //        GrdInv[i, 2] = dtM.Rows[j]["CustomerCode"].ToString();
                    //        GrdInv[i, 3] = dtM.Rows[j]["CustomerName"].ToString();
                    //        GrdInv[i, 4] = dtM.Rows[j]["ItemCode"].ToString();
                    //        GrdInv[i, 5] = dtM.Rows[j]["ItemName"].ToString();
                    //        GrdInv[i, 6] = dtM.Rows[j]["CustomerPartNo"].ToString();
                    //        GrdInv[i, 7] = dtM.Rows[j]["ReceivedQty"].ToString();
                    //        GrdInv[i, 8] = dtM.Rows[j]["Uom"].ToString();

                    //        //dt1 = BL.SelectCustomerReport(TxtLocCode.Text, dt.Rows[j]["SCGrnNo"].ToString(), dt.Rows[j]["RetItemCode"].ToString(), dt.Rows[j]["IssueCode"].ToString(),
                    //        //        MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "BtnProcessShearing");
                    //        //if (dt1.Rows.Count > 0)
                    //        //{
                    //        //    for (int k = 0; k <= dt1.Rows.Count - 1; k++)
                    //        //    {
                    //        //        if (k != 0)
                    //        //        {
                    //        //            GrdGrnSumm.Rows.Add();
                    //        //        }
                    //        //        GrdGrnSumm[GrdGrnSumm.Row - 1, 18] = dt1.Rows[k]["PoNo"].ToString();
                    //        //        GrdGrnSumm[GrdGrnSumm.Row - 1, 19] = dt1.Rows[k]["qty"].ToString();
                    //        //        GrdGrnSumm[GrdGrnSumm.Row - 1, 20] = dt1.Rows[k]["Rate"].ToString();
                    //        //        Double aa = 0.00;
                    //        //        if (Convert.ToString(GrdGrnSumm[GrdGrnSumm.Row - 1, 20]) == "")
                    //        //        {
                    //        //            aa = 0.00;
                    //        //        }
                    //        //        else
                    //        //        {
                    //        //            aa = Convert.ToDouble(GrdGrnSumm[GrdGrnSumm.Row - 1, 20]);
                    //        //        }
                    //        //        GrdGrnSumm[GrdGrnSumm.Row - 1, 21] = (Convert.ToDouble(dt1.Rows[k]["qty"].ToString()) * aa).ToString();
                    //        //    }
                    //        //}
                    //        GrdInv[i, 9] = dtM.Rows[j]["DCNo"].ToString();
                    //        GrdInv[i, 10] = Convert.ToDateTime(dtM.Rows[j]["DCDt"]).ToString("dd/MM/yyyy");
                    //        GrdInv[i, 11] = dtM.Rows[j]["QTY"].ToString();
                    //        GrdInv[i, 12] = dtM.Rows[j]["PendingQty"].ToString();
                    //        j++;
                    //    }
                    //    GrdInv.AutoSizeCols();
                    //    GrdInv.Rows[0].AllowMerging = true;
                    //    GrdInv.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    //}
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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
            FrmV.Show(this);
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblLocHelp.Visible = true;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblLocHelp.Visible = false;
        }

        private void FrmStockTransferInReport_Load(object sender, EventArgs e)
        {           
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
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

        private void FrmStockTransferInReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtDCNo.Clear();
            TxtSCName.Clear();
            TxtFrom.Clear();
            TxtTo.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //GrdInv.Clear();
            GrdInv.DataSource = null;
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

        private void TxtSCName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SubContractor");
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
            FrmV.Show(this);
        }

        private void TxtSCName_Enter(object sender, EventArgs e)
        {
            lblinvHelp.Visible = true;
        }

        private void TxtSCName_Leave(object sender, EventArgs e)
        {
            lblinvHelp.Visible = false;
        }

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SubContractor");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SubContractor");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDCNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DC");
               SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
            FrmV.Show(this);
        }

        private void TxtDCNo_Enter(object sender, EventArgs e)
        {
            lblItemHelp.Visible = true;
        }

        private void TxtDCNo_Leave(object sender, EventArgs e)
        {
            lblItemHelp.Visible = false;
        }

        private void TxtDCNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("DC");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtDCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DC");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerGrnVsDc");
                FrmV.Show(this);
                e.Handled = true;
            }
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
