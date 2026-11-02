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
    public partial class IndentVsPORpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public IndentVsPORpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridIndent.Rows.Count = 1;
            GridIndent.Rows.Count = 9;

            GridIndent.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            GridIndent.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            DataTable dt = new DataTable();
            dt = BL.SelectIndent(TxtLocationCode.Text, TxtIndNo.Text, TxtItemCode.Text,TxtFromDate.Text,TxtToDate.Text,"", "Fill");

            if (dt.Rows.Count > 0)
            {
                GridIndent[0, 0] = "Sl No";
                GridIndent[0, 1] = "Indent No";
                GridIndent[0, 2] = "ItemCode";
                GridIndent[0, 3] = "Indent Quantity";
                GridIndent[0, 4] = "PO No";
                GridIndent[0, 5] = "PO Date";
                GridIndent[0, 6] = "Supplier Code";
                GridIndent[0, 7] = "PO Quantity";
                GridIndent[0, 8] = "Pending Quantity";

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridIndent.Rows.Add();
                    GridIndent[i + 1, 0] = Convert.ToString(dt.Rows[i]["RowNumber"]);
                    GridIndent[i + 1, 1] = Convert.ToString(dt.Rows[i]["IndentNo"]);
                    GridIndent[i + 1, 2] = Convert.ToString(dt.Rows[i]["ItemCode"]);
                    GridIndent[i + 1, 3] = Convert.ToString(dt.Rows[i]["IndentQuantity"]);
                    GridIndent[i + 1, 4] = Convert.ToString(dt.Rows[i]["PoNo"]);
                    GridIndent[i + 1, 5] = Convert.ToString(dt.Rows[i]["PoDate"]);
                    GridIndent[i + 1, 6] = Convert.ToString(dt.Rows[i]["SupCode"]);
                    GridIndent[i + 1, 7] = Convert.ToString(dt.Rows[i]["POQuantity"]);
                    GridIndent[i + 1, 8] = Convert.ToString(dt.Rows[i]["PendingQuantity"]);
                }
            }
            GridIndent.AutoSizeCols();
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "IndLocation":
                        SW.SWComSearch("IndentCallSearch", "LOCATIONIND", "IndLocation", TxtIndNo.Text, TxtItemCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "IndNo":
                        SW.SWComSearch("IndentCallSearch", "INDENTNO", "IndNo", TxtLocationCode.Text, TxtItemCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "ItemCodeInd":
                        SW.SWComSearch("IndentCallSearch", "ITEMCODEIND", "ItemCodeInd", TxtLocationCode.Text, TxtIndNo.Text, "", "", "", "", "", "", "");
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

                    case "IndNo":
                        TxtIndNo.Text = FrmViewNew.listvar;
                        TxtIntDate.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ItemCodeInd":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                Callsearch("IndNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                        Callsearch("IndNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                    Callsearch("IndNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentVsPORpt");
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
            TxtIndNo.Clear();
            TxtIntDate.Clear();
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
            TxtIndNo.Clear();
            TxtIntDate.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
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
    }
}
