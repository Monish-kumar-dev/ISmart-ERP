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
    public partial class PartviceSalesAuditRpt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();


        public PartviceSalesAuditRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxGrdPart.Rows.Count = 1;
            FlxGrdPart.Cols.Count = 7;
            DataTable dt = new DataTable();
            dt = BL.selectSalesAudit(TxtLocCode.Text, TxtPartCo.Text, TxtFromDte.Text, TxtTo.Text, "", "Selected");
            if (dt.Rows.Count > 0)
            {
                FlxGrdPart[0, 0] = "SLNO";
                FlxGrdPart[0, 1] = "Part Code";
                FlxGrdPart[0, 2] = "Part Name";
                FlxGrdPart[0, 3] = "Quantity";
                FlxGrdPart[0, 4] = "SubTotal";
                FlxGrdPart[0, 5] = "Each Comp Weight in Kgs";
                FlxGrdPart[0, 6] = "Total";

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdPart.Rows.Add();
                    FlxGrdPart[i + 1, 0] = i + 1;
                    FlxGrdPart[i + 1, 1] = Convert.ToString(dt.Rows[i]["PartCode"]);
                    FlxGrdPart[i + 1, 2] = Convert.ToString(dt.Rows[i]["PartName"]);
                    FlxGrdPart[i + 1, 3] = Convert.ToString(dt.Rows[i]["Quantity"]);
                    FlxGrdPart[i + 1, 4] = Convert.ToString(dt.Rows[i]["SubTotal"]);
                    FlxGrdPart[i + 1, 5] = Convert.ToString(dt.Rows[i]["Weights"]);
                    FlxGrdPart[i + 1, 6] = Convert.ToString(dt.Rows[i]["Total"]);
                 
                }

                FlxGrdPart.SubtotalPosition = SubtotalPositionEnum.BelowData;
                FlxGrdPart.Subtotal(AggregateEnum.Sum, 2, -1, 3, "Quantity");
                FlxGrdPart.Subtotal(AggregateEnum.Sum, 2, -1, 4, "SubTotal");
                FlxGrdPart.Subtotal(AggregateEnum.Sum, 2, -1, 5, "Weights");
                FlxGrdPart.Subtotal(AggregateEnum.Sum, 2, -1, 6, "Total");
                FlxGrdPart.AutoSizeCols();
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SalesLocation":
                        SW.SWComSearch("PartviseCallSearch", "FUNLOCATION", "SalesLocation", TxtPartCo.Text, "", "","", TxtFromDte.Text, TxtTo.Text, "", "", "");
                        break;

                    case "SalesPart":
                        SW.SWComSearch("PartviseCallSearch", "FUNPART", "SalesPart", TxtLocCode.Text, "", "", "", "", TxtFromDte.Text, TxtTo.Text, "", "");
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
                    case "SalesLocation":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SalesPart":
                        TxtPartCo.Text = FrmViewNew.listvar;
                        TxtPartName.Text = FrmViewNew.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SalesLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                 
                Callsearch("SalesPart");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDte.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFromDte.Text), "ToDate") == false)
                        {
                            TxtFromDte.Text = "";
                            TxtFromDte.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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
                TxtFromDte.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (TxtTo.Text != "")
                {
                    if (TxtFromDte.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDte.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtPartCo.Clear();
            TxtPartName.Clear();
            TxtFromDte.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxGrdPart.Clear();
            FlxGrdPart.Rows.Count = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdPart.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
            PrintDocument pd = FlxGrdPart.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdPart.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void PartviceSalesAuditRpt_Load(object sender, EventArgs e)
        {
            TxtFromDte.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SalesLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SalesLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SalesPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SalesPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PartviceSalesAuditRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            lbllocation.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            lbllocation.Visible = false;
        }

        private void TxtPartCo_Enter(object sender, EventArgs e)
        {
            LBLPART.Visible = true;
        }

        private void TxtPartName_Leave(object sender, EventArgs e)
        {
            LBLPART.Visible = false;
        }

        private void TxtFromDte_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDte);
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


           
    }
}
