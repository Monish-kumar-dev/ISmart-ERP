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


namespace SWOT_MFG

{
    public partial class DeliveryChallenSummaryReport : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public DeliveryChallenSummaryReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void DeliveryChallenSummaryReport_Load(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdDc.Clear();
            //GrdDc.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtDcNo.Clear();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdDc.Rows.Count = 1;
            GrdDc.Cols.Count = 16;

            GrdDc.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            GrdDc.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            DataTable dt = new DataTable();
            dt = BL.SelectDeliveryChallen(TxtLocationCode.Text, TxtCustCode.Text, TxtDcNo.Text, TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, CmbOrderType.Text, "Fill");

            if (dt.Rows.Count > 0)
            {
                GrdDc[0, 0] = "DC No";
                GrdDc[0, 1] = "Dc Date";
                GrdDc[0, 2] = "Order Type";
                GrdDc[0, 3] = "Party Name";
                GrdDc[0, 4] = "PO No";
                GrdDc[0, 5] = "PO Date";
                GrdDc[0, 6] = "Customer Order No";
                GrdDc[0, 7] = "Item Code";
                GrdDc[0, 8] = "Item Name";
                GrdDc[0, 9] = "Customer Part No";
                GrdDc[0, 10] = "Qty";
                GrdDc[0, 11] = "JobCard no";
                GrdDc[0, 12] = "Cust DC No";
                GrdDc[0, 13] = "Cust DC Date";
                GrdDc[0, 14] = "Vehicle No";
                GrdDc[0, 15] = "Remarks";


                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdDc.Rows.Add();
                    GrdDc[i + 1, 0] = Convert.ToString(dt.Rows[i]["DCNo"]);
                    GrdDc[i + 1, 1] = Convert.ToString(dt.Rows[i]["DCDt"]);
                    GrdDc[i + 1, 2] = Convert.ToString(dt.Rows[i]["PoType"]);
                    GrdDc[i + 1, 3] = Convert.ToString(dt.Rows[i]["CustName"]);
                    GrdDc[i + 1, 4] = Convert.ToString(dt.Rows[i]["PONo"]);
                    GrdDc[i + 1, 5] = Convert.ToString(dt.Rows[i]["PoDate"]);
                    GrdDc[i + 1, 6] = Convert.ToString(dt.Rows[i]["CustomerOrderNo"]);
                    GrdDc[i + 1, 7] = Convert.ToString(dt.Rows[i]["PartCode"]);
                    GrdDc[i + 1, 8] = Convert.ToString(dt.Rows[i]["PartName"]);
                    GrdDc[i + 1, 9] = Convert.ToString(dt.Rows[i]["CustomerPartNo"]);
                    GrdDc[i + 1, 10] = Convert.ToString(dt.Rows[i]["Qty"]);
                    GrdDc[i + 1, 11] = Convert.ToString(dt.Rows[i]["JobCardNo"]);
                    GrdDc[i + 1, 12] = Convert.ToString(dt.Rows[i]["CustDcNo"]);
                    GrdDc[i + 1, 13] = Convert.ToString(dt.Rows[i]["CustDcDate"]);
                    GrdDc[i + 1, 14] = Convert.ToString(dt.Rows[i]["VehicleNo"]);
                    GrdDc[i + 1, 15] = Convert.ToString(dt.Rows[i]["Remarks"]);
                }
                GrdDc.SubtotalPosition = SubtotalPositionEnum.BelowData;
                GrdDc.Subtotal(AggregateEnum.Sum, 0, -1, 10, "Total Qty");
            }
            GrdDc.AutoSizeCols();
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "DCLocation":
                        SW.SWComSearch("DeliveryChallanCallSearch", "LOCATIONDC", "DCLocation", TxtDcNo.Text, TxtItemCode.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, CmbOrderType.Text, "", "", "");
                        break;

                    case "ItemCodeDc":
                        SW.SWComSearch("DeliveryChallanCallSearch", "ITEMCODEDC", "ItemCodeDc", TxtLocationCode.Text, TxtDcNo.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, CmbOrderType.Text, "", "", "");
                        break;

                    case "CustCodeDc":
                        SW.SWComSearch("DeliveryChallanCallSearch", "CUSTOMERCODEDC", "CustCodeDc", TxtLocationCode.Text, TxtDcNo.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, CmbOrderType.Text, "", "", "");
                        break;
                    case "DcNo":
                        SW.SWComSearch("DeliveryChallanCallSearch", "DCNO", "DcNo", TxtLocationCode.Text, TxtItemCode.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, CmbOrderType.Text, "", "", "");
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
                    case "DCLocation":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ItemCodeDc":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "CustCodeDc":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "DcNo":
                        TxtDcNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void DeliveryChallenSummaryReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdDc.Clear();
            GrdDc.Rows.Count = 1;
            CmbOrderType.SelectedIndex = -1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtDcNo.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";


                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdDc.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("FromDate", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "ToDate") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("DCLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                FrmV.Show(this);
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
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("DCLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DCLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCodeDc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCodeDc");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCodeDc");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                    FrmV.Show(this);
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
                Callsearch("CustCodeDc");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("CustCodeDc");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustCodeDc");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DcNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("DcNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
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

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DcNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "DeliveryChallenRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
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
    }
}
