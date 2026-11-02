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
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmAnnexureI : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable DtAllocate1 = new DataTable();

        public FrmAnnexureI()
        {
            InitializeComponent();
        }

        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 4; y++)
                {
                    GV[y + 4, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }



        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                   
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                 
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

       

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdAnne1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            if (Cmbstate.Text == "")
            {
                MessageBox.Show("Please Select State");
                return;
            }
            if (CmbType.Text == "")
            {
                MessageBox.Show("Please Select Type");
                return;
            }

            try
            {

                DataTable DtData1 = new DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("Location", typeof(string)));

                string[] miList1 = ChkListCat.CheckedItems.OfType<object>().Select(li => li.ToString()).ToArray();

                for (int i = 0; i < miList1.Length; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["Location"] = miList1[i].ToString();
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                if (CmbType.Text == "Annexure - I")
                {
                    GrdAnne1.Rows.Count = 4;
                    GrdAnne1.Rows.Fixed = 4;
                    GrdAnne1.Cols.Count = 10;
                    dt = BL.SelectAnnexureI(Cmbstate.Text, CmbType.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "Location", DtAllocate1);
                    if (dt.Rows.Count > 0)
                    {
                        //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        // allow merging (that's the whole point)

                        //set merging, dragging and freezing permissions
                        GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                        GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;
                       

                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[2, i] = "ANNEXURE I " + SW.AccountYear().ToString();

                        GrdAnne1[3, 0] = "SI NO";
                        GrdAnne1[3, 1] = "Name of the seller";
                        GrdAnne1[3, 2] = "Seller's TIN";
                        GrdAnne1[3, 3] = "Commodity Code";
                        GrdAnne1[3, 4] = "Invoice No";
                        GrdAnne1[3, 5] = "Invoice Date";
                        GrdAnne1[3, 6] = "Purchase/Receipt value (Rs.)";
                        GrdAnne1[3, 7] = "Rate of tax";
                        GrdAnne1[3, 8] = "VAT/CST paid (Rs.)";
                        GrdAnne1[3, 9] = "Category";

                        GrdAnne1.Rows[0].AllowMerging = true;
                        GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[1].AllowMerging = true;
                        GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[2].AllowMerging = true;
                        GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[3].AllowMerging = true;
                        GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        
                    }
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = dt.Rows[i]["PartyName"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = dt.Rows[i]["TinNo"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 4] = dt.Rows[i]["BillNo"].ToString();
                        if (Convert.ToString(dt.Rows[i]["BillDate"]) == "")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = Convert.ToDateTime(dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = dt.Rows[i]["NetTotal"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = dt.Rows[i]["StPerchentage"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = dt.Rows[i]["TaxAmount"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = dt.Rows[i]["StType"].ToString();
                    }
                    RowHeaderNoComp(GrdAnne1);
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0, -1, 6,"Total");
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Total");
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = "";
                }

                else
                {
                    GrdAnne1.Rows.Count = 4;
                    GrdAnne1.Rows.Fixed = 4;
                    GrdAnne1.Cols.Count = 19;
                    DataTable Dt1 = new DataTable();
                    DataTable Dt2 = new DataTable();
                    dt = BL.SelectAnnexureI(Cmbstate.Text, CmbType.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "Location", DtAllocate1);
                    Dt1 = BL.SelectAnnexureI(Cmbstate.Text, CmbType.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "PONO", DtAllocate1);
                    Dt2 = BL.SelectAnnexureI(Cmbstate.Text, CmbType.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "PONOQTY", DtAllocate1);
                    if (dt.Rows.Count > 0)
                    {
                        //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    
                        // allow merging (that's the whole point)

                        //set merging, dragging and freezing permissions
                        GrdAnne1.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdAnne1.AllowDragging = AllowDraggingEnum.Both;
                        GrdAnne1.AllowFreezing = AllowFreezingEnum.Both;
                       

                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                        for (int i = 0; i < GrdAnne1.Cols.Count; i++)
                            GrdAnne1[2, i] = "ANNEXURE IA " + SW.AccountYear().ToString();

                        GrdAnne1[3, 0] = "SI NO";
                        GrdAnne1[3, 1] = "Name of the seller";
                        GrdAnne1[3, 2] = "Address Of Seller";
                        GrdAnne1[3, 3] = "Seller TIN";
                        GrdAnne1[3, 4] = "Commodity Code";
                        GrdAnne1[3, 5] = "Invoice NO";
                        GrdAnne1[3, 6] = "Invoice Date";
                        GrdAnne1[3, 7] = "Purchase Order No";
                        GrdAnne1[3, 8] = "Purchase Order Date";
                        GrdAnne1[3, 9] = "Purchase Value";
                        GrdAnne1[3, 10] = "Tax Rate";
                        GrdAnne1[3, 11] = "VAT/CST paid";
                        GrdAnne1[3, 12] = "Category";
                        GrdAnne1[3, 13] = "Quantity";
                        GrdAnne1[3, 14] = "Unit";
                        GrdAnne1[3, 15] = "Dispatched Place";
                        GrdAnne1[3, 16] = "lorry Receipt";
                        GrdAnne1[3, 17] = "Delivery Date";
                        GrdAnne1[3, 18] = "Desc.Of Goods";

                        GrdAnne1.Rows[0].AllowMerging = true;
                        GrdAnne1.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[1].AllowMerging = true;
                        GrdAnne1.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[2].AllowMerging = true;
                        GrdAnne1.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdAnne1.Rows[3].AllowMerging = true;
                        GrdAnne1.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;    
                    }
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdAnne1.Rows.Add();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 1] = dt.Rows[i]["PartyName"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 2] = dt.Rows[i]["Address"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 3] = dt.Rows[i]["TinNo"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 5] = dt.Rows[i]["BillNo"].ToString();
                        if (Convert.ToString(dt.Rows[i]["BillDate"]) == "")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 6] = "";    
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 6] =Convert.ToDateTime(dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 9] = dt.Rows[i]["NetTotal"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 10] = dt.Rows[i]["StPerchentage"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 11] = dt.Rows[i]["TaxAmount"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 12] = dt.Rows[i]["StType"].ToString();
                        GrdAnne1[GrdAnne1.Rows.Count - 1, 15] = dt.Rows[i]["City"].ToString();
                        if (Convert.ToString(dt.Rows[i]["InwardDate"]) == "")
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 17] = "";
                        }
                        else
                        {
                            GrdAnne1[GrdAnne1.Rows.Count - 1, 17] =Convert.ToDateTime( dt.Rows[i]["InwardDate"]).ToString("dd/MM/yyyy");
                        }
                        for (int j = 0; j < Dt1.Rows.Count; j++)
                        {
                            if (Convert.ToString(dt.Rows[i]["BillNo"]) == Convert.ToString(Dt1.Rows[j]["BillNo"]))
                            {
                                if (Convert.ToString(dt.Rows[i]["BillDate"]) == Convert.ToString(Dt1.Rows[j]["BillDate"]))
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, 7] = Dt1.Rows[j]["PoNo"].ToString();
                                    if (Convert.ToString(Dt1.Rows[j]["PoDate"]) == "")
                                    {
                                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = "";
                                    }
                                    else
                                    {
                                        GrdAnne1[GrdAnne1.Rows.Count - 1, 8] = Convert.ToDateTime(Dt1.Rows[j]["PoDate"]).ToString("dd/MM/yyyy");
                                    }
                                }
                            }
                        }
                        for (int k = 0; k < Dt2.Rows.Count; k++)
                        {
                            if (Convert.ToString(dt.Rows[i]["BillNo"]) == Convert.ToString(Dt2.Rows[k]["BillNo"]))
                            {
                                if (Convert.ToString(dt.Rows[i]["BillDate"]) == Convert.ToString(Dt2.Rows[k]["BillDate"]))
                                {
                                    GrdAnne1[GrdAnne1.Rows.Count - 1, 13] = Dt2.Rows[k]["Qty"].ToString();
                                }
                            }
                        }
                    }
                    RowHeaderNoComp(GrdAnne1);
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0,-1, 9, "Total");
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0,-1, 11, "Total");
                    GrdAnne1.Subtotal(AggregateEnum.Sum, 0,-1,  13, "Total");
                    GrdAnne1[GrdAnne1.Rows.Count - 1, 0] = "";
                }
                GrdAnne1.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
          
        

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GrdAnne1.Rows.Count = 5;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdAnne1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdAnne1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }


        private void FrmAnnexureI_Load(object sender, EventArgs e)
        {
            try
            {
                TxtAccountYear.Text = SW.AccountYear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                CmbState();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbState()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectAnnexureI(Cmbstate.Text, "", "", "", "", "State", DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                Cmbstate.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    Cmbstate.Items.Add(dt45.Rows[i]["StateName"].ToString());
                }
            }
        }


        private void ListLocation()
        {
            DataTable dt45 = new DataTable();
            dt45 = BL.SelectAnnexureI(Cmbstate.Text, "", "", "", "", "LocationDetails", DtAllocate1);
            if (dt45.Rows.Count > 0)
            {
                ChkListCat.Items.Clear();
                for (int i = 0; i < dt45.Rows.Count; i++)
                {
                    ChkListCat.Items.Add(dt45.Rows[i]["LocationName"].ToString());
                }
            }
        }

        private void Cmbstate_SelectedIndexChanged(object sender, EventArgs e)
        {
            ChkStateAll.Checked = false;
            ListLocation();
        }

        private void ChkStateAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkStateAll.Checked == true)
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker1.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            if (dateTimePicker2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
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

        private void dateTimePicker2_Validated(object sender, EventArgs e)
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

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtTo);
                    e.Handled = true;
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtFrom);
                    e.Handled = true;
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

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
        }
    }
}
