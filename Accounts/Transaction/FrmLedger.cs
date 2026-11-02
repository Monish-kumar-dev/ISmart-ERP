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
    public partial class FrmLedger : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        
        public FrmLedger()
        {
            InitializeComponent();
        }

        public void TrailBalanceCall(string FromDate,string ToDate,string AccCode,EventArgs e)
        {
            CmbLedgertype.Text = "Particular";
            TxtFrom.Text = FromDate;
            TxtTo.Text = ToDate;
            TxtLedger.Text = AccCode;
            btnHome_Click("", e);
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           //SW.SWRowHeaderNoComp(GrdTrial);
           //GrdTrial.Rows.Count = 2;
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
              
           }
           CmbLedgertype.Text = "Particular";
           BtnOutStanding.Enabled = false;
           btnHome.Focus();
            //GrdTrial.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Blue;
          // this.BackColor = Color.FromArgb(191, 219, 255);
           
          
           //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
           //GrdTrial.Rows = 0;
           //GrdTrial.Rows = 5;
           //GrdTrial.FixedRows = 4;
           //GrdTrial.Cols = 14;

           
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdTrial.Cols - 1, "CY MYUTEC ANAND PVT. LTD  " + SW.AccountYear().ToString());
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdTrial.Cols - 1, Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy"));
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, GrdTrial.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
           //GrdTrial.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, GrdTrial.Cols - 1, true);
           //GrdTrial.set_MergeRow(0, true);
           //GrdTrial.set_MergeRow(1, true);
           //GrdTrial.set_MergeRow(2, true);
           //GrdTrial.set_MergeRow(3, true);
           ////GrdTrial[2, 0] = "Falls Under";
           ////GrdTrial[2, 1] = "Main Group";
           ////GrdTrial[2, 2] = "Sub Group";
           ////GrdTrial[2, 3] = "Sub Group 1";
           ////GrdTrial[2, 4] = "Account Head";
           ////GrdTrial[2, 5] = "Account Code";
           ////GrdTrial[2, 6] = "Particulars";
           ////GrdTrial[2, 7] = "Opening Balance";
           ////GrdTrial[2, 8] = "Open Type";
           //GrdTrial[2, 9] = "Transactions";
           //GrdTrial[2, 10] = "Transactions";
           ////GrdTrial[2, 11] = "Closing Balance";
           ////GrdTrial[2, 12] = "Closing Type";

           //GrdTrial[3, 0] = "Falls Under";
           //GrdTrial[3, 1] = "Main Group";
           //GrdTrial[3, 2] = "Sub Group";
           //GrdTrial[3, 3] = "Sub Group 1";
           //GrdTrial[3, 4] = "Account Head";
           //GrdTrial[3, 5] = "Account Code";
           //GrdTrial[3, 6] = "Particulars";
           //GrdTrial[3, 7] = "Opening Balance";
           //GrdTrial[3, 8] = "Open Type";
           //GrdTrial[3, 9] = "Debit";
           //GrdTrial[3, 10] = "Credit";
           //GrdTrial[3, 11] = "Closing Balance";
           //GrdTrial[3, 12] = "Closing Type";
           //GrdTrial[3, 13] = "Cr/Dr"; 



         
        }
        private void LoadLedgers()
        {
            dt = BL.SelectLedgerDetails(TxtAccountYear.Text, "AccountLedger", TxtLedger.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtGroup.Text, CmbFilterType.Text, TxtSearch.Text, TxtLocCode.Text);
            if (dt.Rows.Count > 0)
            {
                GrdTrial.Rows.Count = 3;
                GrdTrial.Rows.Fixed = 3;
                GrdTrial.Cols.Count = 6;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                GrdTrial.AllowFreezing = AllowFreezingEnum.Both;
                //foreach (Column c in GrdTrial.Cols)
                //{
                //    c.AllowMerging = true;
                //}



                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[0, i] = SW.strCompanyName.ToUpper() +" " +SW.AccountYear().ToString();
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");

                GrdTrial[2, 0] = "Account Code";
                GrdTrial[2, 1] = "Particulars";
                GrdTrial[2, 2] = "Group Name";
                GrdTrial[2, 3] = "Falls Under";
                GrdTrial[2, 4] = "Flag";
                GrdTrial[2, 5] = "Account Code";

                GrdTrial.Rows[0].AllowMerging = true;
                GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[1].AllowMerging = true;
                GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdTrial.Rows[2].AllowMerging = true;
                GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdTrial.Rows.Add();

                    GrdTrial[GrdTrial.Rows.Count - 1, 0] = dt.Rows[i]["AccCode"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 1] = dt.Rows[i]["AccName"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 2] = dt.Rows[i]["AccHead"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 3] = dt.Rows[i]["FallsUnder"].ToString();
                    GrdTrial[GrdTrial.Rows.Count - 1, 4] = 1;
                    GrdTrial[GrdTrial.Rows.Count - 1, 5] = dt.Rows[i]["AccCode"].ToString();


                }
                for (int i = 0; i < GrdTrial.Cols.Count; i++)
                    GrdTrial.Cols[i].Visible = true;

                GrdTrial.Cols[4].Visible = false;
                GrdTrial.Cols[5].Visible = false;
                GrdTrial.AutoSizeCols();
                GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                GrdTrial.Cols[0].Width = GrdTrial.Width / 4;
                GrdTrial.Cols[1].Width = GrdTrial.Width / 4;
                GrdTrial.Cols[2].Width = GrdTrial.Width / 4;
                GrdTrial.Cols[3].Width = GrdTrial.Width / 4;
            }

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Group":
                        MdlAuto.ReplaceSearch = 1;
                        String StrGrp = "select distinct AccHead from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and Loccode='" +TxtLocCode.Text +"' ";
                        if (TxtLedger.Text != "Press F1 For Help" && TxtLedger.Text != "")
                        {
                            StrGrp = StrGrp + "and" + " " + "AccCode=" + "'" + TxtLedger.Text + "'";
                        }
                        SW.SWComSearch(StrGrp, "Group", "AccHead", "", this, "where", "Group", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        break;
                    case "Ledger":
                        MdlAuto.ReplaceSearch = 1;
                        String Str = "select distinct AccCode,AccName,AccHead from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "'  and Loccode='" + TxtLocCode.Text + "' ";
                        if (TxtGroup.Text != "Press F1 For Help" && TxtGroup.Text != "")
                        {
                            Str = Str + "and" + " " + "AccHead=" + "'" + TxtGroup.Text + "'";
                        }
                        SW.SWComSearch(Str, "Ledger", "AccCode", "AccName", this, "where", "Account Code", "Particulars", "Asc", "AccHead", "Group", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "LocationCode":
                        MdlAuto.ReplaceSearch = 1;
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "LocationCode", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Group":
                        TxtGroup.Text = FrmView.listvar;
                        break;

                    case "Ledger":
                        TxtLedger.Text = FrmView.listvar;
                        break;

                    case "LocationCode":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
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
            //if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdTrial.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
            
            

          
        }

        //private void BtnCancel_Click(object sender, EventArgs e)
        //{
        //    SW.SWCntrlsClear(this);
        //    dt.Rows.Clear();
        //}

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdTrial.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdTrial.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void GrdTrial_KeyDown(object sender, KeyEventArgs e)
       {
           if (e.KeyCode == Keys.Enter)
           {
               if (Convert.ToString(GrdTrial[3, 1]) == "Voucher No")
               {
                   OpenLedger();
               }
               else
               {
                   if (Convert.ToString(GrdTrial[3, 0]) == "Particulars" && Convert.ToString(GrdTrial[GrdTrial.Row, 0]) == "Closing Balance")
                   {
                       if (SW.SWGet_Name("billreference", "tbl_account", "AccCode", TxtLedger.Text) == "YES")
                       {
                           if (TxtLedger.Text.StartsWith("VC"))
                           {
                               FrmSupplierPayable SupPay = new FrmSupplierPayable();
                               SupPay.LegderCall(TxtLedger.Text,TxtTo.Text);
                               SupPay.Show(this);
                           }
                           else if (TxtLedger.Text.StartsWith("ARD") || TxtLedger.Text.StartsWith("DLR") || TxtLedger.Text.StartsWith("C"))
                           {
                               FrmCustomerReceivable SupPay = new FrmCustomerReceivable();
                               SupPay.LedgerCall(TxtLedger.Text, TxtTo.Text);
                               SupPay.Show(this);
                           }
                           else if (TxtLedger.Text.StartsWith("A"))
                           {
                               FrmOtherReceivable SupPay = new FrmOtherReceivable();
                               SupPay.LedgerCall(TxtLedger.Text, TxtTo.Text);
                               SupPay.Show(this);
                           }
                       }
                   }
                   else
                   {
                       CallAccountDetails(GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), 0].ToString(), GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), GrdTrial.Cols.Count - 1].ToString());
                   }
               }
           }
           else if (e.KeyCode == Keys.Escape)
           {
               if (GrdTrial.Row > 1)
               {
                   if (GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), GrdTrial.Cols.Count - 2].ToString() == "3")
                   {
                       CallAccountDetails(GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), GrdTrial.Cols.Count - 1].ToString(), GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), GrdTrial.Cols.Count - 1].ToString());
                   }
                   else if (GrdTrial[Convert.ToInt16(GrdTrial.Row.ToString()), GrdTrial.Cols.Count - 2].ToString() == "2")
                   {
                       LoadLedgers();
                   }
               }
           }
        }

        private void OpenLedger()
        {
            if (Convert.ToString(GrdTrial[3, 1]) != "")
            {
                if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Purchase Bill")
                {
                    if (Convert.ToDateTime(GrdTrial[GrdTrial.Row, 0]) > Convert.ToDateTime("30/06/2017"))
                    {
                        FrmPurchesBillEntryGST PopPurchesBillEntryGST = new FrmPurchesBillEntryGST();
                        PopPurchesBillEntryGST.Show(this);
                        PopPurchesBillEntryGST.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                    else
                    {
                        FrmPurchesBillEntry PopPurchesBillEntry = new FrmPurchesBillEntry();
                        PopPurchesBillEntry.Show(this);
                        PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                        
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Asset Journal")
                {
                    if (Convert.ToDateTime(GrdTrial[GrdTrial.Row, 0]) > Convert.ToDateTime("30/06/2017"))
                    {
                        FrmPurchesBillEntryCapGST PopPurchesBillEntryGST = new FrmPurchesBillEntryCapGST();
                        PopPurchesBillEntryGST.Show(this);
                        PopPurchesBillEntryGST.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                    else
                    {
                        FrmPurchesBillEntryCap PopPurchesBillEntry = new FrmPurchesBillEntryCap();
                        PopPurchesBillEntry.Show(this);
                        PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Expenses Journal")
                {
                    if (Convert.ToDateTime(GrdTrial[GrdTrial.Row, 0]) > Convert.ToDateTime("30/06/2017"))
                    {
                        FrmExpenseJournalGST PopPurchesBillEntryGST = new FrmExpenseJournalGST();
                        PopPurchesBillEntryGST.Show(this);
                        PopPurchesBillEntryGST.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                    else
                    {
                        FrmExpenseJournal PopPurchesBillEntry = new FrmExpenseJournal();
                        PopPurchesBillEntry.Show(this);
                        PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Bank Payment")
                {
                    FrmBankPayments PopPurchesBillEntry = new FrmBankPayments();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Cash Payment")
                {
                    FrmCashPayments PopPurchesBillEntry = new FrmCashPayments();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Bank Receipt")
                {
                    FrmBankReceipt PopPurchesBillEntry = new FrmBankReceipt();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Cash Receipt")
                {
                    FrmCashReceipts PopPurchesBillEntry = new FrmCashReceipts();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Credit Note")
                {
                    FrmCreditNote PopPurchesBillEntry = new FrmCreditNote();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Debit Note")
                {
                    FrmDebitNote PopPurchesBillEntry = new FrmDebitNote();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Sales")
                {
                    if (Convert.ToDateTime(GrdTrial[GrdTrial.Row, 0]) > Convert.ToDateTime("30/06/2017"))
                    {
                        //frmInvoiceGST PopPurchesBillEntry = new frmInvoiceGST();
                        //PopPurchesBillEntry.Show(this);
                        //PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                    else
                    {
                        //frmInvoice PopPurchesBillEntry = new frmInvoice();
                        //PopPurchesBillEntry.Show(this);
                        //PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                    }
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Contra Entry")
                {
                    FrmContraEntry PopPurchesBillEntry = new FrmContraEntry();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Adjustment Journal")
                {
                    FrmGenJournal PopPurchesBillEntry = new FrmGenJournal();
                    PopPurchesBillEntry.Show(this);
                    PopPurchesBillEntry.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }
                else if (Convert.ToString(GrdTrial[GrdTrial.Row, 4]) == "Import Purchase Bill")
                {
                    FrmImportPurchaseBillGST PopImportPurchaseBillGST = new FrmImportPurchaseBillGST();
                    PopImportPurchaseBillGST.Show(this);
                    PopImportPurchaseBillGST.LedgerCall(Convert.ToString(GrdTrial[GrdTrial.Row, 1]));
                }

            }
        }

        private void CallAccountDetails(string AccCode,string strAccCode)
        {
            C1.Win.C1FlexGrid.CellStyle cc = this.GrdTrial.Styles.Add("ColumnColor");
            cc.BackColor = Color.SpringGreen;
            C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdTrial.Styles.Add("ColumnColor1");
            cc1.BackColor = Color.LightCoral;
            C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdTrial.Styles.Add("ColumnColor2");
            cc2.BackColor = Color.MediumSlateBlue;
            if (TxtAccountYear.Text == "")
            {
                TxtAccountYear.Text = SW.AccountYear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
            }

            if (SW.SWGet_Name("billreference", "tbl_account", "AccCode", AccCode) == "YES")
            {
                BtnOutStanding.Enabled = true;
                TxtLedger.Text = AccCode;
            }
            if (AccCode == strAccCode && ChkMonthly.Checked==true)
            {
                dt = BL.SelectLedgerDetails(TxtAccountYear.Text, "AccountMonth", strAccCode, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "MonthWise",CmbFilterType.Text,TxtSearch.Text,TxtLocCode.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdTrial.Rows.Count = 4;
                    GrdTrial.Rows.Fixed = 4;
                    GrdTrial.Cols.Count = 8;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                    GrdTrial.AllowFreezing = AllowFreezingEnum.Both;

                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[0, i] = SW.strCompanyName.ToUpper() +" " + SW.AccountYear().ToString();
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                        GrdTrial[2, i] = "Ledger " + dt.Rows[0]["AccType"].ToString();

                    GrdTrial[3, 0] = "Particulars";
                    GrdTrial[3, 1] = "Debit";
                    GrdTrial[3, 2] = "Credit";
                    GrdTrial[3, 3] = "Closing Balance";
                    GrdTrial[3, 4] = "Dr/Cr";
                    GrdTrial[3, 5] = "AccDate";
                    GrdTrial[3, 6] = "Flag";
                    GrdTrial[3, 7] = "AccCode";

                    GrdTrial.Rows[0].AllowMerging = true;
                    GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[1].AllowMerging = true;
                    GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[2].AllowMerging = true;
                    GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdTrial.Rows[3].AllowMerging = true;
                    GrdTrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdTrial.Rows.Add();

                        GrdTrial[GrdTrial.Rows.Count - 1, 0] = dt.Rows[i]["Particulars"].ToString();
                        GrdTrial[GrdTrial.Rows.Count - 1, 1] = dt.Rows[i]["DebitAmount"].ToString();
                        GrdTrial[GrdTrial.Rows.Count - 1, 2] = dt.Rows[i]["CreditAmount"].ToString();
                        GrdTrial[GrdTrial.Rows.Count - 1, 3] = 0;
                        GrdTrial[GrdTrial.Rows.Count - 1, 4] = "Cr";
                        GrdTrial[GrdTrial.Rows.Count - 1, 5] = dt.Rows[i]["AccDate"].ToString();
                        GrdTrial[GrdTrial.Rows.Count - 1, 6] = 2;
                        GrdTrial[GrdTrial.Rows.Count - 1, 7] = dt.Rows[i]["AccCode"].ToString();



                    }
                    double dblClBal = 0;
                    for (int i = GrdTrial.Rows.Fixed; i < GrdTrial.Rows.Count; i++)
                    {
                        double dblDebit = 0;
                        double dblCredit = 0;
                        dblDebit = Convert.ToDouble(GrdTrial[i, 1].ToString());
                        dblCredit = Convert.ToDouble(GrdTrial[i, 2].ToString());
                        dblClBal = (dblClBal + dblDebit) - dblCredit;
                        if (dblClBal >= 0)
                        {
                            GrdTrial[i, 4] = "Dr";
                        }
                        else
                        {
                            GrdTrial[i, 4] = "Cr";
                        }
                        GrdTrial[i, 3] =Math.Round(Math.Abs(dblClBal),2);

                        if (Convert.ToString(GrdTrial[i, 0]) == "Closing Balance")
                        {
                            dblDebit = Convert.ToDouble(GrdTrial[i - 1, 3]);
                            string Flag = Convert.ToString(GrdTrial[i - 1, 4]);

                            if (Flag == "Dr")
                            {
                                GrdTrial[i, 1] = Math.Round(Math.Abs(dblDebit), 2);
                                GrdTrial[i, 2] = 0.00;
                                GrdTrial[i, 4] = "Dr";
                            }
                            else if (Flag == "Cr")
                            {
                                GrdTrial[i, 1] = 0.00;
                                GrdTrial[i, 2] = Math.Round(Math.Abs(dblDebit), 2);
                                GrdTrial[i, 4] = "Cr";
                            }
                        }
                    }

                    GrdTrial.AutoSizeCols();
                    for (int i = 0; i < GrdTrial.Cols.Count; i++)
                         GrdTrial.Cols[i].Visible = true;

                    GrdTrial.Cols[5].Visible = false;
                    GrdTrial.Cols[6].Visible = false;
                    GrdTrial.Cols[7].Visible = false;


                    //GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                    GrdTrial.Cols[0].Width = GrdTrial.Width - 410;
                    GrdTrial.Cols[1].Width = 100;
                    GrdTrial.Cols[2].Width = 100;
                    GrdTrial.Cols[3].Width = 100;
                    GrdTrial.Cols[4].Width = 40;

                    }
                 }
                else if (AccCode != strAccCode || ChkMonthly.Checked==false)
                {
                    string From = TxtFrom.Text, To = TxtTo.Text;
                    if (ChkMonthly.Checked == true)
                    {
                        if (Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "January" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "February" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "March" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "April" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "May" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "June" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "July" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "August" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "September" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "October" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "November" && Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]) != "December")
                        {
                            return;
                        }
                        else
                        {
                            Month(Convert.ToString(GrdTrial[GrdTrial.RowSel, 0]), out From, out To);
                        }
                        dt = BL.SelectLedgerDetails(TxtAccountYear.Text, "AccountMonth", strAccCode, Convert.ToDateTime(From).ToString("MM/dd/yyyy"), Convert.ToDateTime(To).ToString("MM/dd/yyyy"), "Detail", CmbFilterType.Text, TxtSearch.Text,TxtLocCode.Text);
                    }
                    else
                    {
                        dt = BL.SelectLedgerDetails(TxtAccountYear.Text, "AccountMonth", strAccCode, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "Detail", CmbFilterType.Text, TxtSearch.Text,TxtLocCode.Text);
                    }
                     if (dt.Rows.Count > 0)
                    {
                        GrdTrial.Rows.Count = 4;
                        GrdTrial.Rows.Fixed = 4;
                        GrdTrial.Cols.Count = 10;
                        // allow merging (that's the whole point)

                        //set merging, dragging and freezing permissions
                        GrdTrial.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdTrial.AllowDragging = AllowDraggingEnum.Both;
                        GrdTrial.AllowFreezing = AllowFreezingEnum.Both;

                        for (int i = 0; i < GrdTrial.Cols.Count; i++)
                            GrdTrial[0, i] = SW.strCompanyName.ToUpper()+" " + SW.AccountYear().ToString();
                        for (int i = 0; i < GrdTrial.Cols.Count; i++)
                            GrdTrial[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                        for (int i = 0; i < GrdTrial.Cols.Count; i++)
                            GrdTrial[2, i] = "Ledger " + dt.Rows[0]["AccType"].ToString();

                        GrdTrial[3, 0] = "Date";
                        GrdTrial[3, 1] = "Voucher No";
                        GrdTrial[3, 2] = "Particulars";
                        GrdTrial[3, 3] = "Narration";
                        GrdTrial[3, 4] = "Voucher Type";
                        GrdTrial[3, 5] = "Debit";
                        GrdTrial[3, 6] = "Credit";
                        GrdTrial[3, 7] = "Flag";
                        GrdTrial[3, 8] = "AccCode";
                        GrdTrial[3, 9] = "Balance";

                        GrdTrial.Rows[0].AllowMerging = true;
                        GrdTrial.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdTrial.Rows[1].AllowMerging = true;
                        GrdTrial.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdTrial.Rows[2].AllowMerging = true;
                        GrdTrial.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdTrial.Rows[3].AllowMerging = true;
                        GrdTrial.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        double dblDebit = 0;
                        double dblCredit = 0;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdTrial.Rows.Add();

                            GrdTrial[GrdTrial.Rows.Count - 1, 0] = Convert.ToDateTime(dt.Rows[i]["Dat"].ToString()).ToString("dd/MM/yyyy");
                            GrdTrial[GrdTrial.Rows.Count - 1, 1] = dt.Rows[i]["VoucherNo"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 2] = dt.Rows[i]["Particulars"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 3] = dt.Rows[i]["Narration"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 4] = dt.Rows[i]["VoucherType"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 5] = dt.Rows[i]["DebitAmount"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 6] = dt.Rows[i]["CreditAmount"].ToString();
                            GrdTrial[GrdTrial.Rows.Count - 1, 7] = 3;
                            GrdTrial[GrdTrial.Rows.Count - 1, 8] = dt.Rows[i]["AccCode1"].ToString();

                            /// For Show Total Debit & Credit Amount Between Period By HARISH_01/09/2017 For Cy Mytech
                            /// 
                            if (i > 0 && i < (dt.Rows.Count - 1))
                            {
                                if(!string.IsNullOrEmpty(dt.Rows[i]["DebitAmount"].ToString()))
                                {
                                    dblDebit = dblDebit + Convert.ToDouble(dt.Rows[i]["DebitAmount"].ToString());
                                }
                                if (!string.IsNullOrEmpty(dt.Rows[i]["CreditAmount"].ToString()))
                                {
                                    dblCredit = dblCredit + Convert.ToDouble(dt.Rows[i]["CreditAmount"].ToString());
                                }
                                
                            }


                        }
                        double dblOpen = 0;
                        double dblClose = 0;
                        for (int i = 4; i < GrdTrial.Rows.Count - 1; i++)
                        {


                            dblClose = (dblOpen + Convert.ToDouble(GrdTrial[i, 5].ToString())) - Convert.ToDouble(GrdTrial[i, 6].ToString());
                           //St Matname = (SW.CurrencyFormat(dblClose, true, 2, "INR").Replace("₹", "").Replace("", ""));

       
                            string strContent =(SW.CurrencyFormat(dblClose, true, 2, "INR").Replace("₹", string.Empty));

                            //GrdTrial[i, 9] = SW.CurrencyFormat(dblClose, true, 2, "INR");
                            GrdTrial[i, 9] = strContent;
                            //String s = new String('₹',Convert.ToInt16(SW.CurrencyFormat(dblClose, true, 2, "INR")));
                            //Console.WriteLine("The initial string: '{0}'", s);
                            //s = s.Replace('₹', "");

                            dblOpen = dblClose;
                            string strContentnew = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 5]), true, 2, "INR").Replace("₹", string.Empty));
                            string strContentnew1 = (SW.CurrencyFormat(Convert.ToDouble(GrdTrial[i, 6]), true, 2, "INR").Replace("₹", string.Empty));
                            GrdTrial[i, 5] = strContentnew;
                            GrdTrial[i, 6] = strContentnew1;
                        }
                        GrdTrial.Rows.Add();
                        GrdTrial[GrdTrial.Rows.Count - 2, 2] = "Total Debit & Credit";
                        GrdTrial.Rows[GrdTrial.Rows.Count - 2].Style = cc1;
                        string strContentnew11 = (SW.CurrencyFormat(Math.Round(dblDebit, 2), true, 2, "INR").Replace("₹", string.Empty));
                        string strContentnew12 = (SW.CurrencyFormat(Math.Round(dblCredit, 2), true, 2, "INR").Replace("₹", string.Empty));
                        GrdTrial[GrdTrial.Rows.Count - 2, 5] = strContentnew11;
                        GrdTrial[GrdTrial.Rows.Count - 2, 6] = strContentnew12;



                        GrdTrial[GrdTrial.Rows.Count - 1, 2] = "Closing Balance";
                        GrdTrial.Rows[GrdTrial.Rows.Count - 1].Style = cc2;
                        if (dblClose <= 0)
                        {
                            GrdTrial[GrdTrial.Rows.Count-1, 5] = "0.00";
                            string strContentnew111 = (SW.CurrencyFormat(Math.Round(dblClose, 2), true, 2, "INR").Replace("₹", string.Empty));
                            GrdTrial[GrdTrial.Rows.Count - 1, 6] = strContentnew111;
                        }
                        else
                        {
                            string strContentnew112 = (SW.CurrencyFormat(Math.Round(dblClose, 2), true, 2, "INR").Replace("₹", string.Empty));
                            GrdTrial[GrdTrial.Rows.Count - 1, 5] = strContentnew112; 
                            GrdTrial[GrdTrial.Rows.Count-1, 6] = "0.00";
                        }
                        for (int i = 0; i < GrdTrial.Cols.Count; i++)
                            GrdTrial.Cols[i].Visible = true;

                        GrdTrial.Cols[7].Visible = false;
                        GrdTrial.Cols[8].Visible = false;

                        GrdTrial.AutoSizeCols();
                        GrdTrial.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                        GrdTrial.Cols[0].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[1].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[2].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[3].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[4].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[5].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[6].Width = GrdTrial.Width / 8;
                        GrdTrial.Cols[9].Width = GrdTrial.Width / 8;
                        GrdTrial.Rows[4].Style = cc;

                    }
                }
            
        }

        private void Month(string Month,out string From,out string To)
        {
            From = TxtFrom.Text;
            To = TxtTo.Text;
            switch(Month)
            {
                case "January":
                    From = "01/01/" + MdlAuto.StrAccYear.Substring(5,4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(5, 4)), 01) + "/01/" + MdlAuto.StrAccYear.Substring(5, 4);
                    break;

                case "February":
                    From = "01/02/" + MdlAuto.StrAccYear.Substring(5, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(5, 4)), 02) + "/02/" + MdlAuto.StrAccYear.Substring(5, 4);
                    break;
                case "March":
                    From = "01/03/" + MdlAuto.StrAccYear.Substring(5, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(5, 4)), 03) + "/03/" + MdlAuto.StrAccYear.Substring(5, 4);
                    break;
                case "April":
                    From = "01/04/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 04) + "/04/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "May":
                    From = "01/05/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 05) + "/05/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "June":
                    From = "01/06/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 06) + "/06/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "July":
                    From = "01/07/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 07) + "/07/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "August":
                    From = "01/08/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 08) + "/08/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "September":
                    From = "01/09/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 09) + "/09/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "October":
                    From = "01/10/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 10) + "/10/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "November":
                    From = "01/11/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 11) + "/11/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
                case "December":
                    From = "01/12/" + MdlAuto.StrAccYear.Substring(0, 4);
                    To = DateTime.DaysInMonth(Convert.ToInt32(MdlAuto.StrAccYear.Substring(0, 4)), 12) + "/12/" + MdlAuto.StrAccYear.Substring(0, 4);
                    break;
            }
        }

        private void GrdTrial_LeaveCell(object sender, EventArgs e)
        {
           
        }

        private void GrdTrial_Click(object sender, EventArgs e)
        {

        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            TxtAccountYear.Text = SW.AccountYear();
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
            if (TxtLedger.Text == "Press F1 For Help")
            {
                TxtLedger.Text = "";
            }
            if (TxtGroup.Text == "Press F1 For Help")
            {
                TxtGroup.Text = "";
            }
            if (TxtLedger.Text != "")
            {
                CallAccountDetails(TxtLedger.Text, TxtLedger.Text);
            }
            else
            {
                LoadLedgers();
            }
        }

        private void TxtLedger_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Ledger");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
            FrmV.Show(this);
        }

        private void TxtLedger_Enter(object sender, EventArgs e)
        {
            if (TxtLedger.Text.Length == 0)
            {
                TxtLedger.Text = "Press F1 For Help";
                TxtLedger.ForeColor = Color.LightGray;
            }
        }

        private void TxtLedger_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Ledger");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtLedger.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLedger_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Ledger");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtLedger.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLedger_Leave(object sender, EventArgs e)
        {
            if (TxtLedger.Text.Length == 0)
            {
                TxtLedger.Text = "Press F1 For Help";
                TxtLedger.ForeColor = Color.LightGray;
            }
        }

        private void TxtGroup_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Group");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
            FrmV.Show(this);
        }

        private void TxtGroup_Enter(object sender, EventArgs e)
        {
            if (TxtGroup.Text.Length == 0)
            {
                TxtGroup.Text = "Press F1 For Help";
                TxtGroup.ForeColor = Color.LightGray;
            }
        }

        private void TxtGroup_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtGroup.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtGroup.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGroup_Leave(object sender, EventArgs e)
        {
            if (TxtGroup.Text.Length == 0)
            {
                TxtGroup.Text = "Press F1 For Help";
                TxtGroup.ForeColor = Color.LightGray;
            }
        }

        private void CmbLedgertype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbLedgertype.Text == "All")
            {
                TxtLedger.Enabled = false;
                TxtGroup.Enabled = false;
                GrdTrial.Rows.Count = 3;
            }
            else if (CmbLedgertype.Text == "Particular")
            {
                TxtLedger.Enabled = true;
                TxtGroup.Enabled = true;
                GrdTrial.Rows.Count = 3;
            }
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            CmbLedgertype.Text = "Particular";
            GrdTrial.Rows.Count = 3;
            CmbFilterType.SelectedIndex = -1;
            BtnOutStanding.Enabled = true;
            TxtSearch.Clear();
            TxtLedger.Clear();
            TxtGroup.Clear();
        }

        private void TxtLedger_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbFilterType.Text == "Value")
            {
                SW.SWNumeric(TxtSearch.Text, e);
            }
        }

        private void CmbFilterType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtSearch.Clear();
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == true)
                {
                                      
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                else
                {
                    TxtFrom.Text = "";
                    MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                }
               

              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
                if (Convert.ToDateTime(TxtTo.Text) < Convert.ToDateTime(TxtFrom.Text))
                {
                    MessageBox.Show("To date should not be less than from date");
                    TxtTo.Text = "";
                }
                else
                {
                    return;
                }
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == true)
                {

                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                else
                {
                    TxtTo.Text = "";
                    MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                }
               



            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOutStanding_Click(object sender, EventArgs e)
        {
            if (TxtLedger.Text.StartsWith("VC"))
            {
                FrmSupplierPayable SupPay = new FrmSupplierPayable();
                SupPay.LegderCall(TxtLedger.Text,TxtTo.Text);
                SupPay.Show(this);
            }
            else if (TxtLedger.Text.StartsWith("ARD") || TxtLedger.Text.StartsWith("DLR") || TxtLedger.Text.StartsWith("C"))
            {
                FrmCustomerReceivable SupPay = new FrmCustomerReceivable();
                SupPay.LedgerCall(TxtLedger.Text, TxtTo.Text);
                SupPay.Show(this);
            }
            else if (TxtLedger.Text.StartsWith("A"))
            {
                FrmOtherReceivable SupPay = new FrmOtherReceivable();
                SupPay.LedgerCall(TxtLedger.Text, TxtTo.Text);
                SupPay.Show(this);
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                        FrmV.ShowDialog(this);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
 
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LedgerRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
