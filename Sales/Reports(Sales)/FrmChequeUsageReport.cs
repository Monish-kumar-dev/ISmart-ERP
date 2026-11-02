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
    public partial class FrmChequeUsageReport : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }


        public FrmChequeUsageReport()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Vendor":
                    SW.SWComSearch("Marketcallsearch1", "VendorCode", "Vendor", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Vendor":
                    DataTable at = new DataTable();   
                    txtVendorCode.Text = FrmViewNew.listvar;
                    txtVendorName.Text = FrmViewNew.ListSubVar;
                    at = BL.SelectChequeUsage("", FrmViewNew.listvar, "bank");
                    if (at.Rows.Count > 0)
                    {
                        txtbank.Text=at.Rows[0]["BankName"].ToString();
                        txtbranch.Text = at.Rows[0]["Branch"].ToString();
                    }
                    break;
            }
        }

        private void LoadReport()
        {


            if (txtVendorCode.Text != "")
                    {
                  DataTable dt=new DataTable();
                        DataTable Dt1=new DataTable();
                        DataTable Data = new DataTable();
                        DataTable Data1 = new DataTable();
                        DataTable Dt2 = new DataTable();
                        dt = BL.SelectChequeUsage(MdlAuto.StrAccYearNew, txtVendorCode.Text, "BtnProcess");
                        if (dt.Rows.Count > 0)
                        {
                            GrdChequeusage.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                            GrdChequeusage.Rows.Count = 3;
                            GrdChequeusage.Rows.Fixed = 3;
                            GrdChequeusage.Cols.Count = 10;
                            // allow merging (that's the whole point)

                            //set merging, dragging and freezing permissions
                            GrdChequeusage.AllowMerging = AllowMergingEnum.RestrictCols;
                            GrdChequeusage.AllowDragging = AllowDraggingEnum.Both;
                            GrdChequeusage.AllowFreezing = AllowFreezingEnum.Both;

                            GrdChequeusage.Rows[0].AllowMerging = true;
                            GrdChequeusage.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                            GrdChequeusage.Rows[1].AllowMerging = true;
                            GrdChequeusage.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                            GrdChequeusage.Cols[0].AllowMerging = true;
                            for (int i = 0; i < GrdChequeusage.Cols.Count; i++)
                            {
                                GrdChequeusage[0, i] = txtVendorCode.Text + " - " + txtVendorName.Text;
                            }
                            for (int i = 0; i < GrdChequeusage.Cols.Count; i++)
                            {
                                GrdChequeusage[1, i] = txtbank.Text + " -  " + txtbranch.Text;
                            }

                           
                          
                            GrdChequeusage[2, 0] = "SI NO";
                            GrdChequeusage[2, 1] = "Voucher No";
                            GrdChequeusage[2, 2] = "Cheque no";
                            GrdChequeusage[2, 3] = "Date";
                            GrdChequeusage[2, 4] = "Amount";
                            GrdChequeusage[2, 5] = "Invoice No";
                            GrdChequeusage[2, 6] = "Inv Amount";
                            GrdChequeusage[2, 7] = "Debit No";
                            GrdChequeusage[2, 8] = "Value of Cr.Note";
                            GrdChequeusage[2, 9] = "Ch.Amount";
                         

                          
                            GrdChequeusage.Cols[0].Width = 50;
                            GrdChequeusage.Cols[1].Width = 200;
                            GrdChequeusage.Cols[2].Width = 100;
                            GrdChequeusage.Cols[3].Width = 100;
                            GrdChequeusage.Cols[4].Width = 150;
                            GrdChequeusage.Cols[5].Width = 300;
                            GrdChequeusage.Cols[6].Width = 150;
                            GrdChequeusage.Cols[7].Width = 150;
                            GrdChequeusage.Cols[8].Width = 150;
                             GrdChequeusage.Cols[9].Width = 150;


                           
                        }
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdChequeusage.Rows.Add();
                            GrdChequeusage[GrdChequeusage.Rows.Count - 1, 1] = dt.Rows[i]["VoucherNo"].ToString();
                            GrdChequeusage[GrdChequeusage.Rows.Count - 1, 2] = dt.Rows[i]["DDChequeno"].ToString();
                            if (Convert.ToString(dt.Rows[i]["VoucherDate"].ToString()) == "")
                            {
                                GrdChequeusage[GrdChequeusage.Rows.Count - 1, 3] = "";
                            }
                            else
                            {
                                GrdChequeusage[GrdChequeusage.Rows.Count - 1, 3] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                            }
                            GrdChequeusage[GrdChequeusage.Rows.Count - 1, 4] = dt.Rows[i]["TotalAmount"].ToString();

                            Dt1 = BL.SelectChequeUsage(MdlAuto.StrAccYearNew, dt.Rows[i]["VoucherNo"].ToString(), "InvoiceProcess");
                         string Invoice = "", credit = "",DebitNote="";
                       
                              double TotalShare=0;
                              double creditamount = 0, DebitnoteAmount=0;
                            
                            if (Dt1.Rows.Count > 0)
                          {                           
                            for (int j = 0; j < Dt1.Rows.Count; j++)
                            {                             
                                    if (Dt1.Rows[j]["crdr"].ToString() == "Debit")
                                    {

                                        Invoice = Invoice + Dt1.Rows[j]["invoiceno"].ToString() + ",";
                                        TotalShare = TotalShare + Convert.ToDouble(Dt1.Rows[j]["InvoiceAmount"].ToString());
                                    }
                                    else
                                    {
                                        credit = credit + Dt1.Rows[j]["invoiceno"].ToString() + "/Rs." + Dt1.Rows[j]["InvoiceAmount"].ToString() + ",";
                                        creditamount = creditamount + Convert.ToDouble(Dt1.Rows[j]["InvoiceAmount"].ToString());
                                    }                             
                                
                                }                              
                            }

                            Dt2 = BL.SelectChequeUsage(MdlAuto.StrAccYearNew, dt.Rows[i]["VoucherNo"].ToString(), "DebitProcess");
                            if (Dt2.Rows.Count > 0)
                            {
                                for (int k = 0; k < Dt2.Rows.Count; k++)
                                {
                                    if (Dt2.Rows[k]["crdr"].ToString() == "Debit")
                                    {

                                        DebitNote = DebitNote + Dt2.Rows[k]["invoiceno"].ToString() + "/Rs." + Dt2.Rows[k]["InvoiceAmount"].ToString() + ",";
                                        DebitnoteAmount = DebitnoteAmount + Convert.ToDouble(Dt2.Rows[k]["InvoiceAmount"].ToString());
                                    }
                                    else
                                    {
                                        credit = credit + Dt2.Rows[k]["invoiceno"].ToString() + "/Rs." + Dt2.Rows[k]["InvoiceAmount"].ToString() + ",";
                                        creditamount = creditamount + Convert.ToDouble(Dt2.Rows[k]["InvoiceAmount"].ToString());
                                    }
                                }

                            }
                            


                                    GrdChequeusage[GrdChequeusage.Rows.Count - 1, 5]=Invoice;
                                    GrdChequeusage[GrdChequeusage.Rows.Count - 1, 6] = SW.STRndFormatNo(TotalShare, 2).ToString("F2");
                                    GrdChequeusage[GrdChequeusage.Rows.Count - 1, 7] = DebitNote;
                                    GrdChequeusage[GrdChequeusage.Rows.Count - 1, 8] = credit;
                                    GrdChequeusage[GrdChequeusage.Rows.Count - 1, 9] = SW.STRndFormatNo((TotalShare + DebitnoteAmount - creditamount), 2).ToString("F2");

                     
                        }
                        RowHeaderNoComp(GrdChequeusage);
                       // GrdChequeusage.AutoSizeCols();
                        GrdChequeusage.Cols[0].Width = 50;
                        GrdChequeusage[0, 0] = "";
                        GrdChequeusage[1, 0] = "";


                    }
                

        }
        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count -3; y++)
                {
                    GV[y+3 , 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void txtVendorName_DoubleClick(object sender, EventArgs e)
        {
           
            Callsearch("Vendor");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChequeUsage");
            FrmV.ShowDialog(this);
       
        }
        

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (txtVendorCode.Text != "")
            {
                LoadReport();
            }
            else
            {
                MessageBox.Show("Choose the Vendor", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdChequeusage.Rows.Count = 0;
            GrdChequeusage.Rows.Count = 1;
            txtVendorName.Clear();
            txtVendorCode.Clear();
            txtbank.Clear();
            txtbranch.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdChequeusage.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdChequeusage.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdChequeusage.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void txtVendorName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChequeUsage");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtVendorName_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtVendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ChequeUsage");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtVendorName_Enter(object sender, EventArgs e)
        {
            LblF11.Visible = true;
        }

        private void txtVendorName_Leave(object sender, EventArgs e)
        {
            LblF11.Visible = false;
        }

        private void FrmChequeUsageReport_Load(object sender, EventArgs e)
        {
            LblF11.Visible = false;
            CmbExport.SelectedIndex = 0;
            CmbExport.Enabled = false;
        }



    }
}
