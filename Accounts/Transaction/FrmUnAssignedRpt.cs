using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmUnAssignedRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        
        DataTable dt = new DataTable();
        SqlConnection con;
        
       
        public FrmUnAssignedRpt()
        {
            InitializeComponent();
        }

        private void FrmUnAssignedRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                RndUnAssig.Checked = true;
                groupBox1.Visible = true;
               // LoadReport();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            LoadReport();
        }

        private void LoadReport()
        {
            try
            {

                DataSet DS = new DataSet();
                if (RndUnAssig.Checked == true)
                {
                    DS = BL.SelectUnAssignedLedger(MdlAuto.StrAccYear, "UnAssignedLedger","");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        FlxUnAssignedRpt.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        FlxUnAssignedRpt.Rows = 0;
                        FlxUnAssignedRpt.Rows = 4;
                        FlxUnAssignedRpt.FixedRows = 4;
                        FlxUnAssignedRpt.Cols = 4;
                        FlxUnAssignedRpt[2, 0] = "Account Code";
                        FlxUnAssignedRpt[2, 1] = "Account Name";
                        FlxUnAssignedRpt[2, 2] = "Debit";
                        FlxUnAssignedRpt[2, 3] = "Credit";

                        FlxUnAssignedRpt[3, 0] = "Account Code";
                        FlxUnAssignedRpt[3, 1] = "Account Name";
                        FlxUnAssignedRpt[3, 2] = "Debit";
                        FlxUnAssignedRpt[3, 3] = "Credit";
                        FlxUnAssignedRpt.set_MergeCol(0, true);
                        FlxUnAssignedRpt.set_MergeCol(1, true);
                        FlxUnAssignedRpt.set_MergeCol(2, true);
                        FlxUnAssignedRpt.set_MergeCol(3, true);
                        FlxUnAssignedRpt.set_RowHeight(3, 30);
                        FlxUnAssignedRpt.WordWrap = true;
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            FlxUnAssignedRpt.Rows = FlxUnAssignedRpt.Rows + 1;
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 0] = DS.Tables[0].Rows[i]["AccountCode"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 1] = DS.Tables[0].Rows[i]["AccountName"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 2] = DS.Tables[0].Rows[i]["Debit"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 3] = DS.Tables[0].Rows[i]["Credit"];
                        }

                        FlxUnAssignedRpt.Rows += 1;

                        FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 1] = "TOTAL";
                        for (int i = 2; i < FlxUnAssignedRpt.Cols; i++)
                        {
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, i] = FlxUnAssignedRpt.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, FlxUnAssignedRpt.Rows - 2, i);
                        }

                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlxUnAssignedRpt.Cols - 1, "UN-ASSIGNED LEDGERS");
                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, FlxUnAssignedRpt.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        FlxUnAssignedRpt.set_MergeRow(0, true);
                        FlxUnAssignedRpt.set_RowHidden(1, true);
                        FlxUnAssignedRpt.set_ColWidth(1, 350);
                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlxUnAssignedRpt.Rows - 1, 0, FlxUnAssignedRpt.Rows - 1, FlxUnAssignedRpt.Cols - 1, true);

                    }
                }
                else if (RndUnBalanced.Checked == true)
                {
                    DS = BL.SelectUnAssignedLedger(MdlAuto.StrAccYear, "UnBalancedLedger","");
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        FlxUnAssignedRpt.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        FlxUnAssignedRpt.Rows = 0;
                        FlxUnAssignedRpt.Rows = 4;
                        FlxUnAssignedRpt.FixedRows = 4;
                        FlxUnAssignedRpt.Cols = 5;
                        FlxUnAssignedRpt[2, 0] = "Voucher No";
                        FlxUnAssignedRpt[2, 1] = "Voucher Date";
                        FlxUnAssignedRpt[2, 2] = "Debit";
                        FlxUnAssignedRpt[2, 3] = "Credit";
                        FlxUnAssignedRpt[2, 4] = "Balance";

                        FlxUnAssignedRpt[3, 0] = "Voucher No";
                        FlxUnAssignedRpt[3, 1] = "Voucher Date";
                        FlxUnAssignedRpt[3, 2] = "Debit";
                        FlxUnAssignedRpt[3, 3] = "Credit";
                        FlxUnAssignedRpt[3, 4] = "Balance";
                        FlxUnAssignedRpt.set_MergeCol(0, true);
                        FlxUnAssignedRpt.set_MergeCol(1, true);
                        FlxUnAssignedRpt.set_MergeCol(2, true);
                        FlxUnAssignedRpt.set_MergeCol(3, true);
                        FlxUnAssignedRpt.set_MergeCol(4, true);
                        FlxUnAssignedRpt.set_RowHeight(3, 30);
                        FlxUnAssignedRpt.WordWrap = true;
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            FlxUnAssignedRpt.Rows = FlxUnAssignedRpt.Rows + 1;
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 0] = DS.Tables[0].Rows[i]["VoucherNo"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 1] = DS.Tables[0].Rows[i]["VoucherDate"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 2] = DS.Tables[0].Rows[i]["DebitAmount"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 3] = DS.Tables[0].Rows[i]["CreditAmount"];
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 4] = (Convert.ToDouble(DS.Tables[0].Rows[i]["CreditAmount"]) - Convert.ToDouble(DS.Tables[0].Rows[i]["DebitAmount"])).ToString("F2");
                        }

                        FlxUnAssignedRpt.Rows += 1;

                        FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, 1] = "TOTAL";
                        for (int i = 2; i < FlxUnAssignedRpt.Cols; i++)
                        {
                            FlxUnAssignedRpt[FlxUnAssignedRpt.Rows - 1, i] = FlxUnAssignedRpt.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 3, i, FlxUnAssignedRpt.Rows - 2, i);
                        }

                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, FlxUnAssignedRpt.Cols - 1, "UN-BALANCED LEDGERS");
                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, FlxUnAssignedRpt.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        FlxUnAssignedRpt.set_MergeRow(0, true);
                        FlxUnAssignedRpt.set_RowHidden(1, true);
                        FlxUnAssignedRpt.set_ColWidth(0, 330);
                        FlxUnAssignedRpt.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, FlxUnAssignedRpt.Rows - 1, 0, FlxUnAssignedRpt.Rows - 1, FlxUnAssignedRpt.Cols - 1, true);

                    }
                }
                else if (RbtnTracking.Checked == true)
                {
                    DS = BL.SelectTracking(MdlAuto.StrAccYear, "Tracking","","",0);
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        GrdTrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdTrans.Rows = 1;
                        GrdTrans.Rows = 2;
                        GrdTrans.FixedRows = 2;
                        GrdTrans.Cols = 3;
                        GrdTrans[1, 0] = "Transactions Name";
                        GrdTrans[1, 1] = "No of Trasactions";
                        GrdTrans[1, 2] = "No of GacTrasactions";

                        //GrdTrans.WordWrap = true;
                        for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                        {
                            GrdTrans.Rows = GrdTrans.Rows + 1;
                            GrdTrans[GrdTrans.Rows - 1, 0] = DS.Tables[0].Rows[i]["Type"];
                            GrdTrans[GrdTrans.Rows - 1, 1] = DS.Tables[0].Rows[i]["TotalInvoice"];
                            GrdTrans[GrdTrans.Rows - 1, 2] = DS.Tables[0].Rows[i]["GacTransaction"];
                            double Totaltrans = 0;
                            double TotalGacTrans = 0;
                            Totaltrans = Convert.ToDouble(DS.Tables[0].Rows[i]["TotalInvoice"]);
                            TotalGacTrans = Convert.ToDouble(DS.Tables[0].Rows[i]["GacTransaction"]);
                            if (Totaltrans > TotalGacTrans)
                            {
                                GrdTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrans.Rows - 1, 0, GrdTrans.Rows - 1, GrdTrans.Cols - 1,Color.Green);
                            }
                            else if (Totaltrans < TotalGacTrans)
                            {
                                GrdTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdTrans.Rows - 1, 0, GrdTrans.Rows - 1, GrdTrans.Cols - 1, Color.Red);
                            }
                           
                        }

                        GrdTrans.Rows += 1;

                        GrdTrans[GrdTrans.Rows - 1, 0] = "TOTAL";
                        for (int i = 1; i < GrdTrans.Cols; i++)
                        {
                            GrdTrans[GrdTrans.Rows - 1, i] = GrdTrans.Aggregate(C1.Win.C1FlexGrid.AggregateEnum.Sum, 1, i, GrdTrans.Rows - 2, i);
                        }

                        GrdTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdTrans.Cols - 1, "TRACKING");
                        GrdTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdTrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdTrans.set_MergeRow(0, true);

                        GrdTrans.set_ColWidth(0, 180);
                        GrdTrans.set_ColWidth(1, 150);
                        GrdTrans.set_ColWidth(2, 150);
                        GrdTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdTrans.Rows - 1, 0, GrdTrans.Rows - 1, GrdTrans.Cols - 1, true);

                    }
                }
                else
                {
                    FlxUnAssignedRpt.Rows = 0;
                    FlxUnAssignedRpt.Rows = 4;
                    FlxUnAssignedRpt.FixedRows = 4;
                    FlxUnAssignedRpt.Cols = 4;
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

        private void FrmUnAssignedRpt_FormClosed(object sender, FormClosedEventArgs e)
        {

        }

        private void FrmUnAssignedRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmUnAssignedRpt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void RndUnBalanced_CheckedChanged(object sender, EventArgs e)
        {
            if (RndUnBalanced.Checked == true)
            {
              //  GrpTrans.Visible = false;
                GrpReport.Visible = true;
                GrdTrans.Visible = false;
                GrdMisstrans.Visible = false;
                FlxUnAssignedRpt.Visible = true;
                GrdMisstrans.Rows = 1;
                GrdTrans.Rows = 1;
                BtnExcelExport.Visible = true;
                LoadReport();
            }
           
        }

        private void RndUnAssig_CheckedChanged(object sender, EventArgs e)
        {
            if (RndUnAssig.Checked == true)
            {

                GrdTrans.Visible = false;
                GrdMisstrans.Visible = false;
                FlxUnAssignedRpt.Visible = true;
                GrdMisstrans.Rows = 1;
                GrdTrans.Rows = 1; BtnExcelExport.Visible = true;
                LoadReport();
            }
           
        }

        private void RbtnTracking_CheckedChanged(object sender, EventArgs e)
        {
            if (RbtnTracking.Checked == true)
            {
              
                FlxUnAssignedRpt.Visible = false;
                GrdTrans.Visible = true;
                GrdMisstrans.Visible = true;
               // GrpReport.Visible = false;
               // GrpTrans.BringToFront();
                GrdMisstrans.Rows = 1;
                GrdTrans.Rows = 1; 
                BtnExcelExport.Visible = false;
                LoadReport();
            }
        }

        private void FillMisssingTrans()
        {

            int selectedRow = GrdTrans.Row;
            int TotalRow = GrdTrans.Rows - 1;
            if (selectedRow > 1 && selectedRow < TotalRow)
            {
                string TransactionName = GrdTrans[selectedRow, 0].ToString();
                Double TransactionCount = Convert.ToDouble(GrdTrans[selectedRow, 1]);
                Double GacTransCount = Convert.ToDouble(GrdTrans[selectedRow, 2]);
                if (TransactionCount > GacTransCount)
                {
                    DataSet DtTrans = new DataSet();
                    DtTrans = BL.SelectTracking(MdlAuto.StrAccYear, "FillMissTrans", "", TransactionName, 0);
                    if (DtTrans.Tables[0].Rows.Count > 0)
                    {
                        GrdMisstrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdMisstrans.Rows = 1;
                        GrdMisstrans.Rows = 2;
                        GrdMisstrans.FixedRows = 2;
                        GrdMisstrans.Cols = 3;
                        GrdMisstrans[1, 0] = "Voucher No";
                        GrdMisstrans[1, 1] = "Voucher Date";
                        GrdMisstrans[1, 2] = "Transaction Name";
                        for (int i = 0; i < DtTrans.Tables[0].Rows.Count; i++)
                        {
                            GrdMisstrans.Rows = GrdMisstrans.Rows + 1;
                            GrdMisstrans[GrdMisstrans.Rows - 1, 0] = DtTrans.Tables[0].Rows[i]["VoucherNo"];
                            GrdMisstrans[GrdMisstrans.Rows - 1, 1] = DtTrans.Tables[0].Rows[i]["VoucherDate"];
                            GrdMisstrans[GrdMisstrans.Rows - 1, 2] = DtTrans.Tables[0].Rows[i]["Type"];
                        }
                        GrdMisstrans.AutoSizeCol(0);
                        GrdMisstrans.AutoSizeCol(1);
                        GrdMisstrans.AutoSizeCol(2);
                        GrdMisstrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdMisstrans.Cols - 1, "MISSING GAC TRANSACTIONS");
                        GrdMisstrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdTrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdMisstrans.set_MergeRow(0, true);
                    }
                }
                else if (TransactionCount < GacTransCount)
                {
                    DataSet DtGacTrans = new DataSet();
                    DtGacTrans = BL.SelectTracking(MdlAuto.StrAccYear, "FillMissTrans", "", TransactionName, 1);
                    if (DtGacTrans.Tables[0].Rows.Count > 0)
                    {
                        GrdMisstrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                        GrdMisstrans.Rows = 1;
                        GrdMisstrans.Rows = 2;
                        GrdMisstrans.FixedRows = 2;
                        GrdMisstrans.Cols = 3;
                        GrdMisstrans[1, 0] = "Voucher No";
                        GrdMisstrans[1, 1] = "Voucher Date";
                        GrdMisstrans[1, 2] = "Transaction Name";
                        for (int i = 0; i < DtGacTrans.Tables[0].Rows.Count; i++)
                        {
                            GrdMisstrans.Rows = GrdMisstrans.Rows + 1;
                            GrdMisstrans[GrdMisstrans.Rows - 1, 0] = DtGacTrans.Tables[0].Rows[i]["VoucherNo"];
                            GrdMisstrans[GrdMisstrans.Rows - 1, 1] = DtGacTrans.Tables[0].Rows[i]["VoucherDate"];
                            GrdMisstrans[GrdMisstrans.Rows - 1, 2] = DtGacTrans.Tables[0].Rows[i]["Type"];
                        }
                        GrdMisstrans.AutoSizeCol(0);
                        GrdMisstrans.AutoSizeCol(1);
                        GrdMisstrans.AutoSizeCol(2);
                        GrdMisstrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdMisstrans.Cols - 1, "MISSING TRANSACTIONS");
                        GrdMisstrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GrdMisstrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdMisstrans.set_MergeRow(0, true);
                    }
                }
                else
                {
                    GrdMisstrans.Rows = 0;
                    GrdMisstrans.Rows = 1;
                }


            }
        }

        private void GrdTrans_KeyDown(object sender, KeyEventArgs e)
        {
           
          FillMisssingTrans();
       }

        private void GrdTrans_MouseClick(object sender, MouseEventArgs e)
        {

            FillMisssingTrans();
        }

        private void GrdTrans_KeyUp(object sender, KeyEventArgs e)
        {
            FillMisssingTrans();
        }

        private void GrdMisstrans_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                int selectedRow = GrdMisstrans.Row;
                int TotalRow = GrdMisstrans.Rows - 1;
                if (selectedRow > 1)
                {
                    if (GrdMisstrans[0, 0].ToString() == "MISSING GAC TRANSACTIONS")
                    {
                        OpenLedger();
                    }



                }
            }
        }


        private void OpenLedger()
        {
            int selectedRow = GrdMisstrans.Row;
            int TotalRow = GrdMisstrans.Rows - 1;
            string TransactionName = GrdMisstrans[selectedRow, 2].ToString();
            string VoucherNo = GrdMisstrans[selectedRow, 0].ToString();
            if (TransactionName != "")
            {
                if (TransactionName == "PurchaseBill Entry")
                {
                    FrmPurchesBillEntry PopPurchesBillEntry = new FrmPurchesBillEntry();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);

                }
                else if (TransactionName == "Asset Journal")
                {
                    FrmPurchesBillEntryCap PopPurchesBillEntry = new FrmPurchesBillEntryCap();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Expense Journal")
                {
                    FrmExpenseJournal PopPurchesBillEntry = new FrmExpenseJournal();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Bank Payment")
                {
                    FrmBankPayments PopPurchesBillEntry = new FrmBankPayments();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Cash Payment")
                {
                    FrmCashPayments PopPurchesBillEntry = new FrmCashPayments();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Bank Receipt")
                {
                    FrmBankReceipt PopPurchesBillEntry = new FrmBankReceipt();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Cash Receipt")
                {
                    FrmCashReceipts PopPurchesBillEntry = new FrmCashReceipts();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Credit Note")
                {
                    FrmCreditNote PopPurchesBillEntry = new FrmCreditNote();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Debit Note")
                {
                    FrmDebitNote PopPurchesBillEntry = new FrmDebitNote();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                //else if (TransactionName == "Invoice")
                //{
                //    frmInvoice PopPurchesBillEntry = new frmInvoice();
                //    PopPurchesBillEntry.Show();
                //    PopPurchesBillEntry.LedgerCall(VoucherNo);
                //}
                else if (TransactionName == "Contra Entry")
                {
                    FrmContraEntry PopPurchesBillEntry = new FrmContraEntry();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "General Journal")
                {
                    FrmGenJournal PopPurchesBillEntry = new FrmGenJournal();
                    PopPurchesBillEntry.Show();
                    PopPurchesBillEntry.LedgerCall(VoucherNo);
                }
                else if (TransactionName == "Import Purchase Bill")
                {
                    FrmImportPurchaseBill ImportPopPurchesBill = new FrmImportPurchaseBill();
                    ImportPopPurchesBill.Show();
                    ImportPopPurchesBill.FillTracking(VoucherNo);
                }
                //else if (TransactionName == "Stock inward")
                //{
                //    FrmInwardNote InwardNote = new FrmInwardNote();
                //    InwardNote.Show();
                //    InwardNote.FillTracking(VoucherNo);
                //}
                //else if (TransactionName == "Sales Return")
                //{
                //    FrmSalesReturn SalesReturn = new FrmSalesReturn();
                //    SalesReturn.Show();
                //    SalesReturn.FillTracking(VoucherNo);
                //}

            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxUnAssignedRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

       

      

      
    }
}
