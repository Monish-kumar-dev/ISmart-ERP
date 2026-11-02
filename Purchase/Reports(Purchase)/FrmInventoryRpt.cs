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
    public partial class FrmInventoryRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public FrmInventoryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridIndent.Rows.Count = 1;
            GridIndent.Cols.Count = 10;

            GridIndent.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            GridIndent.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            DataTable dt = new DataTable();
            dt = BL.InventoryReport(TxtLocationCode.Text, TxtSubGroupCode.Text, TxtItemCode.Text, TxtFromDate.Text, TxtToDate.Text, TxtMainGroupCodeS.Text, "Fill");

            if (dt.Rows.Count > 0)
            {
                GridIndent[0, 0] = "Sl No";
                GridIndent[0, 1] = "Grn No";
                GridIndent[0, 2] = "GrnDate";
                GridIndent[0, 3] = "Main Group";
                GridIndent[0, 4] = "Sub Group";
                GridIndent[0, 5] = "Item Code";
                GridIndent[0, 6] = "Item Name";
                GridIndent[0, 7] = "Quantity";
                GridIndent[0, 8] = "Rate";
                GridIndent[0, 9] = "Value";
                
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridIndent.Rows.Add();
                    //GridIndent[i + 1, 0] = Convert.ToString(dt.Rows[i]["RowNumber"]);
                    GridIndent[i + 1, 1] = Convert.ToString(dt.Rows[i]["GrnNo"]);
                    GridIndent[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");

                    GridIndent[i + 1, 3] = Convert.ToString(dt.Rows[i]["MainGroupCode"]);
                    GridIndent[i + 1, 4] = Convert.ToString(dt.Rows[i]["SubGroupCode"]);

                    GridIndent[i + 1, 5] = Convert.ToString(dt.Rows[i]["ItemCode"]);
                    GridIndent[i + 1, 6] = Convert.ToString(dt.Rows[i]["ItemName"]);
                    GridIndent[i + 1, 7] = Convert.ToString(dt.Rows[i]["ReceivedQty"]);
                    GridIndent[i + 1, 8] = Convert.ToString(dt.Rows[i]["Rate"]);
                    GridIndent[i + 1, 9] = Convert.ToString(dt.Rows[i]["Value"]);
                }
            }
            GridIndent.AutoSizeCols();
            SW.SWRowHeaderNocomp(GridIndent);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "IndLocation":
                        SW.SWComSearch("InventoryCallSearch", "LOCATIONIND", "IndLocation", TxtMainGroupCodeS.Text, TxtItemCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "ItemCodeInd":
                        SW.SWComSearch("InventoryCallSearch", "ITEMCODEIND", "ItemCodeInd", TxtLocationCode.Text, TxtItemCode.Text,TxtMainGroupCodeS.Text,TxtSubGroupCode.Text, "", "", "", "", "");
                        break;

                    case "Maingroup":
                        SW.SWComSearch("InventoryCallSearch", "Maingroup", "Maingroup", TxtLocationCode.Text, TxtItemCode.Text, "", TxtSubGroupCode.Text, "", "", "", "", "");
                        break;

                    case "Subgroup":
                        SW.SWComSearch("InventoryCallSearch", "Subgroup", "Subgroup", TxtLocationCode.Text, TxtItemCode.Text, TxtMainGroupCodeS.Text, "", "", "", "", "", "");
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
                    case "IndLocation":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "ItemCodeInd":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Maingroup":
                        TxtMainGroupCodeS.Text = FrmViewNew.listvar;
                        TxtMainGpName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Subgroup":
                        TxtSubGroupCode.Text = FrmViewNew.listvar;
                        TxtSubGroupName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("IndLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIndNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Maingroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCodeInd");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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
                        Callsearch("IndLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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

        private void TxtIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Maingroup");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("ItemCodeInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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
                    Callsearch("IndLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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

        private void TxtIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Maingroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCodeInd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {
        
        }

        private void TxtToDate_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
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
                TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void IndentVsPORpt_Load(object sender, EventArgs e)
        {
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GridIndent.Clear();
            GridIndent.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocName.Clear();
            TxtMainGroupCodeS.Clear();
            TxtMainGpName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();


        }

        private void IndentVsPORpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GridIndent.Clear();
            GridIndent.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocName.Clear();
            TxtMainGroupCodeS.Clear();
            TxtMainGpName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSubGroupCode.Clear();
            TxtSubGroupName.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";


                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GridIndent.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridIndent.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridIndent.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSubGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Subgroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Subgroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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

        private void TxtSubGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("Subgroup");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "InventoryRpt");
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

        private void TxtFromDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("FromDate", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "ToDate") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDate);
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

        private void TxtToDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtToDate);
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
