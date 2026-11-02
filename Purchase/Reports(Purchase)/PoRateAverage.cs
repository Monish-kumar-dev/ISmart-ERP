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
    public partial class PoRateAverage : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        public PoRateAverage()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxGrdPo.Rows.Count = 1;
            FlxGrdPo.Cols.Count = 10;


            FlxGrdPo.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            //FlxGrdPo.Cols[1].TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdPo.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
           
            DataTable dt = new DataTable();
            dt = BL.selectAverage(TxtLocCode.Text, TxtItemCode.Text, TxtFromDate.Text, TxtToDate.Text, "", "select");
            Double Avg = 0;
            if (dt.Rows.Count > 0)
            {
                FlxGrdPo[0, 0] = "SlNo";
                FlxGrdPo[0, 1] = "PO No";
                FlxGrdPo[0, 2] = "PO Date";
                FlxGrdPo[0, 3] = "Supplier Code";
                FlxGrdPo[0, 4] = "Supplier Name";
                FlxGrdPo[0, 5] = "Item Code";
                FlxGrdPo[0, 6] = "Item Name";
                FlxGrdPo[0, 7] = "Order Quantity";
                FlxGrdPo[0, 8] = "Rate ";
                FlxGrdPo[0, 9] = "Average Rate";


                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdPo.Rows.Add();
                    FlxGrdPo[i + 1, 0] = i + 1;
                    FlxGrdPo[i + 1, 1] = Convert.ToString(dt.Rows[i]["PoNo"]);
                    FlxGrdPo[i + 1, 2] = Convert.ToString(dt.Rows[i]["PoDate"]);
                    FlxGrdPo[i + 1, 3] = Convert.ToString(dt.Rows[i]["SupCode"]);
                    FlxGrdPo[i + 1, 4] = Convert.ToString(dt.Rows[i]["PartyName"]);
                    FlxGrdPo[i + 1, 5] = Convert.ToString(dt.Rows[i]["ItemCode"]);
                    FlxGrdPo[i + 1, 6] = Convert.ToString(dt.Rows[i]["ItemName"]);
                    FlxGrdPo[i + 1, 7] = Convert.ToString(dt.Rows[i]["OrderQuantity"]);
                    FlxGrdPo[i + 1, 8] = Convert.ToString(dt.Rows[i]["Rate"]);
                    FlxGrdPo[i + 1, 9] = Convert.ToDouble(dt.Rows[i]["avgrate"]);
                   
                    //if (Convert.ToString(dt.Rows[i]["Rate"]) != "")
                    //{
                    //     Avg = Avg + Convert.ToDouble(dt.Rows[i]["Rate"]);
                    //}

                }
                //for (int j = 1; j < FlxGrdPo.Rows.Count; j++)
                //{
                //    FlxGrdPo[j, 9] = Math.Round((Avg / dt.Rows.Count), 2);
                //}

                //for (int k = 1; k < FlxGrdPo.Rows.Count; k++)
                //{
                //    var Results = from row in dt.AsEnumerable()
                //                  where ((row.Field<string>("PoNo") == Convert.ToString(FlxGrdPo[k, 1])))
                //                  select row;

                //    DataTable Found = new DataTable();
                //    if (Results.Any())
                //    {
                //        Found = Results.CopyToDataTable();
                //    }
                //    int Count = 0;
                //    if (Found.Rows.Count > 0)
                //    {
                //        Count = Found.Rows.Count;
                //    }
                //    else
                //    {
                //        Count = 0;
                //    }
                //}

                 

            }
            FlxGrdPo.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            FlxGrdPo.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlxGrdPo.Cols[9].AllowMerging = true;
            FlxGrdPo.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            FlxGrdPo.AutoSizeCols();
            //SW.SWRowHeaderNocomp(FlxGrdPo);
            //c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
            //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 10, "AccQty");
            //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 11, "CondAccQty");
            //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 12, "ReworkQty");
            //c1FlexGrid1.Subtotal(AggregateEnum.Sum, 0, -1, 13, "RejQty");


            FlxGrdPo.SubtotalPosition = SubtotalPositionEnum.BelowData;
            FlxGrdPo.Subtotal(AggregateEnum.Sum, 6, -1, 7, "OrderQuantity");
            FlxGrdPo.Subtotal(AggregateEnum.Sum, 6, -1, 8, "Rate");
           
            
     


        }



        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "AvgLocation":
                        SW.SWComSearch("AverageCallSearch", "LOCATION", "AvgLocation", TxtItemCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "AvgItem":
                        SW.SWComSearch("AverageCallSearch", "ITEMNAME", "AvgItem", TxtLocCode.Text, "", "", "", "", "", "", "", "");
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
                    case "AvgLocation":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "AvgItem":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItmName.Text = FrmViewNew.ListSubVar;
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
                Callsearch("AvgLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("AvgLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AvgLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AvgItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int KeyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyCode)
                    {
                        Callsearch("AvgItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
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

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AvgItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PoRateAverage");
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

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {
    
        }

        private void TxtToDate_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void PoRateAverage_Load(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItmName.Clear();
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxGrdPo.Clear();
            FlxGrdPo.Rows.Count = 1;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtItemCode.Clear();
            TxtItmName.Clear();
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FlxGrdPo.Clear();
            FlxGrdPo.Rows.Count = 1;
        }

        private void PoRateAverage_FormClosing(object sender, FormClosingEventArgs e)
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

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxGrdPo.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25 ;
            m.Bottom = 25;
            FlxGrdPo.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xlsx)|*.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdPo.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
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

      
