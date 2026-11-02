using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Text.RegularExpressions;
using System.IO;
namespace SWOT_MFG
{
    public partial class FrmNonAccCreditNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;                    
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        string CreditDate = "";
        DataTable dtCreditDet = new DataTable();
        DataTable DtCost = new DataTable();
        Double PTotalDebit = 0;
        string ChkAccountCode = "";
        String LState = "", VState = "";
        string ChkByTo = "";
        SqlConnection con;
        string allow = "";
        string FlagG = "CN";

        public FrmNonAccCreditNote()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            DTP3.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
           // DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            DTP4.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
            //DTP4.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
            Watermark();
        }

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

        private void Watermark()
        {
            try
            {
                txtSLocCode.ForeColor = Color.Gray;
                txtSLocCode.Text = "Press F1 For Help";
                this.txtSLocCode.Leave += new System.EventHandler(this.txtSLocCode_Leave);
                this.txtSLocCode.Enter += new System.EventHandler(this.txtSLocCode_Enter);

                TxtSCreditNoteNo.ForeColor = Color.Gray;
                TxtSCreditNoteNo.Text = "Press F1 For Help";
                this.TxtSCreditNoteNo.Leave += new System.EventHandler(this.TxtSCreditNoteNo_Leave);
                this.TxtSCreditNoteNo.Enter += new System.EventHandler(this.TxtSCreditNoteNo_Enter);

                txtCustName.ForeColor = Color.Gray;
                txtCustName.Text = "Press F1 For Help";
                this.txtCustName.Leave += new System.EventHandler(this.txtCustName_Leave);
                this.txtCustName.Enter += new System.EventHandler(this.txtCustName_Enter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CodeGen()
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        FlagG = "CN";
                        TxtCreditNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtCreditNoteDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                            txtCodeGen.Text = Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM");
                            string strmaxdate = "";
                            strmaxdate = SW.SWGetMaxDate("Tbl_CreditNoteHt", "CreditNoteDate", "Codegen", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "", "");
                            if (strmaxdate.ToString() != "")
                                TxtCreditNoteDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                        }
                        txtCodeGen.Text = Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM");

                        if (MdlAuto.AccSerialNo == 0)
                        {
                            IntIncNo = SW.SWGetMaxCodeFour("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear,"AgainsReference",CmbAgnstRef.Text);
                        }
                        else if (MdlAuto.AccSerialNo == 1)
                        {
                            IntIncNo = SW.SWGetMaxCodeThree("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "AgainsReference", CmbAgnstRef.Text);
                        }
                        //TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                        TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                    }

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
        private void CodeGennew()
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("MM/dd/yyyy")) == true)
                        {

                            FlagG = "CN";
                            txtCodeGen.Text = Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM");
                            //IntIncNo = SW.SWGetMaxCodeThree("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                IntIncNo = SW.SWGetMaxCodeThree("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                IntIncNo = SW.SWGetMaxCode1("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                            }
                           // TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + FlagG;
                            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                        }
                        else
                        {
                            TxtCreditNoteDate.Text = "";
                            MessageBox.Show("Voucher Date Should be Within the Accounting Year");
                        }
                    }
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
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    DeleteTable();
                    InsertTable(StrFlagtype);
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

        private void InsertTable(string FlagType)
        {
            try
            {

                if (StrAction == "Save")
                {
                    FlagG = "CN";
                    txtCodeGen.Text = Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        IntIncNo = SW.SWGetMaxCodeFour("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "AgainsReference", CmbAgnstRef.Text);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        IntIncNo = SW.SWGetMaxCodeThree("Tbl_CreditNoteHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "AgainsReference", CmbAgnstRef.Text);
                    }
                    //TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo));

                    if (CmbAgnstRef.Text == "Line Rejection")
                    {
                        TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "CN";
                    }
                    else if (CmbAgnstRef.Text == "Against Debit")
                    {
                        TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "PC";
                    }
                    else if (CmbAgnstRef.Text == "Sale Return")
                    {
                        TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "SR";
                    }


                }


                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                DataTable DtAllocate2 = new DataTable();

                //////string com = TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text;// +'/' + TxtAccountYear.Text;   
                //string com = TxtLocationCode.Text.Substring(6) + txtCodeGen.Text + TxtCreditNoteNo.Text;// +'/' + TxtAccountYear.Text;
                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("CreditNoteNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AgainstRef", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("SelectCheck", typeof(string)));
                DtData.Columns.Add(new DataColumn("CreditAmount", typeof(string)));

                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
                DtData.Columns.Add(new DataColumn("GSTPercentage", typeof(string)));
                DtData.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtData.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("CGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("IGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
                {
                    //if (Convert.ToBoolean(Convert.ToInt16(GrdCreditNote.Rows[i].Cells[5].Value)) == true)
                    //{

                        DRow = DtData.NewRow();
                        DRow["CreditNoteNo"] = Convert.ToString(com);
                        DRow["AgainstRef"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[0].Value);
                        DRow["InvoiceNo"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[1].Value);
                        DRow["InvoiceDate"] = Convert.ToDateTime(GrdCreditNote.Rows[i].Cells[2].Value).ToString("MM/dd/yyyy");
                        DRow["InvoiceAmount"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[3].Value);
                        DRow["BalanceAmount"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[4].Value);
                        DRow["SelectCheck"] = Convert.ToInt16(GrdCreditNote.Rows[i].Cells[5].Value);
                        DRow["CreditAmount"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[10].Value);

                        DRow["ItemCode"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[6].Value);
                        DRow["ItemName"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[7].Value);
                        DRow["Qty"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[8].Value);
                        DRow["Rate"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[9].Value);

                        DRow["Balance"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[11].Value);
                        DRow["CrDr"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[12].Value);
                        DRow["VoucherNo"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[13].Value);
                        DRow["GSTPercentage"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[14].Value);
                        DRow["CGST"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[15].Value);
                        DRow["SGST"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[16].Value);
                        DRow["IGST"] = Convert.ToString(GrdCreditNote.Rows[i].Cells[17].Value);
                        DRow["SlNo"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    //}

                }

                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("CreditNoteNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Debit", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["CreditNoteNo"] = Convert.ToString(com);
                    DRow1["ByTo"] = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                    DRow1["AccountCode"] = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    DRow1["AccountName"] = Convert.ToString(GrdAccount.Rows[i].Cells[2].Value);
                    DRow1["Debit"] = Convert.ToString(GrdAccount.Rows[i].Cells[3].Value);
                    DRow1["Credit"] = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }

                DtAllocate2 = DtCost;
                
                String Cancel = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }

            dt = BL.NonAccountCreditNote(com.ToString(), TxtCreditNoteDate.Text, TxtAccountYear.Text, TxtCustomerCode.Text, TxtCustomerName.Text, TxtCustomerRefNo.Text, TxtTotalAmount.Text,
            TxtAmountInWords.Text, TxtRemarks.Text, TxtCreditNoteNo.Text.ToString().Substring(0, 5) , SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            DtAllocate, DtAllocate1, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text,TxtLocationCode.Text,txtGoodsValue.Text,txtServiceValue.Text,txtOtherValue.Text,
            cmbSeriveType.Text,txtTaxableValuePer.Text,txtTaxableValue.Text,txtProviderPer.Text,txtProviderValue.Text,txtRecipientPer.Text,txtRecipientValue.Text,txtServiceTaxApplicable.Text,
            cmbtds.Text,txtTdsTypeCode.Text,txtTdsTypeName.Text,txtTdsValue.Text,TxtTDSPer.Text,TxtTDSAmt.Text,txtTds30kvalue.Text,txtTdsAdvance.Text,txttransporter.Text,txtMaterial.Text,txtOthers.Text,txtReimbursement.Text,DtAllocate2,CmbAgnstRef.Text);



            DataTable dt1 = new DataTable();
            FlagG = "GCN";
            dt1 = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");
            int j = 0;
            string CreditAccount = "0";
            string DebitAccount = "0";
            string DebitAccountName = "";
            string CreditAccountName = "";
            string salHead = "";
            string Narration = "";
            if (ChkCancel.Checked == false)
            {
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    string ByTo = GrdAccount.Rows[i].Cells[0].Value.ToString();
                    string AccCode = GrdAccount.Rows[i].Cells[1].Value.ToString();
                    string Debit = GrdAccount.Rows[i].Cells[3].Value.ToString();
                    string Credit = GrdAccount.Rows[i].Cells[4].Value.ToString();

                    for (j = 0; j <= GrdAccount.Rows.Count - 1; j++)
                    {
                        if (CreditAccount == "0")
                        {
                            if (GrdAccount.Rows[j].Cells[0].Value.ToString() == "TO")
                            {
                                CreditAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                CreditAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }
                    for (j = 0; j <= GrdAccount.RowCount - 1; j++)
                    {
                        if (DebitAccount == "0")
                        {
                            if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "BY")
                            {
                                DebitAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                DebitAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                            }
                        }
                    }



                    string AccountCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    Double DrEntry = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    if (i == 0)
                    {
                        salHead = AccountCode;
                    }
                    Narration = TxtRemarks.Text;
                    DataTable dtTrans = new DataTable();

                    if (ByTo == "BY")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtCreditNoteDate.Text, AccCode, "", Debit, CreditAccountName, "", Narration, "GCN", "BY", TxtAccountYear.Text, "", TxtCreditNoteDate.Text, "0", salHead, "", "", "Insert", "");

                    }
                    if (ByTo == "TO")
                    {
                        dtTrans = BL.GACTransaction(com.ToString(), TxtCreditNoteDate.Text, "", AccCode, Credit, DebitAccountName, "", Narration, "GCN", "BY", TxtAccountYear.Text, "", TxtCreditNoteDate.Text, "0", salHead, "", "", "Insert", "");

                    }

                }
            }
                
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text);
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Credit Note Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    if (StrAction == "Save")
                    {
                        string strInsert = string.Empty;
                        string strInvoice = string.Empty;
                        string strIrnno = string.Empty;
                        //strInsert = "Insert";

                        strInsert = "GenCreditNoteIRN";

                        // strInsert = @"""Insert""";
                        strInvoice = voucherno.ToString();


                        FileInfo config_file = new FileInfo(String.Format(@"{0}bin\CymtecWebAPI\bin\Release\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace("bin", "")));


                        //string str = "\"" + strInsert + "\"" + " " + "\"" + strInvoice + "\"" +"\"" + " ";

                        string str = "\"" + strInsert + "\"" + " " + "\"" + strInvoice + "\"" + " " + "\"" + strIrnno + "\"";

                        //System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);

                        //string str = strInsert.ToString() + " " + com.ToString();

                        //ExecCommand(config_file.ToString(), str);

                        //System.Diagnostics.ProcessStartInfo Process = new System.Diagnostics.ProcessStartInfo();
                        //Process.FileName = config_file.ToString();
                        //Process.Arguments = str;
                        //Process.WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden; //Hides GUI
                        //Process.CreateNoWindow = true; //Hides console

                        System.Diagnostics.Process.Start(config_file.ToString(), str, null, null, null);


                        //FileInfo config_file = new FileInfo(String.Format("{0}\\IsmartCymtecWebApi.exe", Path.GetDirectoryName(Application.StartupPath).Replace(@"CymtecWebAPI\bin\Release", "")));

                        // System.Diagnostics.Process.Start(@"D:/Kohi_Akka_FinalSource/IsmartCymtec_WebApi/IsmartCymtecWebApi/IsmartCymtecWebApi/bin/Debug/IsmartCymtecWebApi.exe", null, null, null);
                        //System.pr "C:\Users\kohila\Desktop\Prema_17-10-2020\WEbAPIConsoleTest\Test\Test\bin\Debug\Test.exe";
                    }


                    SW.SWCntrlsClear(this);
                    GrdCreditNote.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    DtCost.Rows.Clear();
                    ClearControl();
                    if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report1 = new FrmRptView("Reports//CreditNote.rpt", ("({Tbl_CreditNoteHt.CreditNoteNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report1.Show();
                    }
                   
                    SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                 
                    
                    
                    //***Auto Complete
                    DataTable DtSelect = new DataTable();
                    DtSelect = BL.SelectNonAccountCreditNote("", "CustomerRefNoAutoComplete", "", "", "", "", "");
                    SW.SWSetAutoCompleteTextBox(TxtCustomerRefNo, DtSelect);
                    //*****//
                    DTP1.Enabled = true;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtCustomerCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
        private void Digit()
        {
            
          
            if (TxtTDSPer.Text == "") TxtTDSPer.Text = "0.00";
            if (TxtTDSAmt.Text == "") TxtTDSAmt.Text = "0.00";
           
            if (txtReimbursement.Text == "") txtReimbursement.Text = "0.00";
            if (txtOtherValue.Text == "") txtOtherValue.Text = "0.00";
            if (txtGoodsValue.Text == "") txtGoodsValue.Text = "0.00";
            if (txtServiceValue.Text == "") txtServiceValue.Text = "0.00";
            if (txtServiceTaxAmt.Text == "") txtServiceTaxAmt.Text = "0.00";
            if (txtTds30kvalue.Text == "") txtTds30kvalue.Text = "0.00";
            if (txtTdsAdvance.Text == "") txtTdsAdvance.Text = "0.00";
            if (txttransporter.Text == "") txttransporter.Text = "0.00";
            if (txtMaterial.Text == "") txtMaterial.Text = "0.00";
            if (txtOthers.Text == "") txtOthers.Text = "0.00";
            if (txtTdsValue.Text == "") txtTdsValue.Text = "0.00";


        }
        private void CheckDate(string Date)
        {
            DateTime CreditDate = Convert.ToDateTime(Date);
            if (CreditDate >= Convert.ToDateTime("01/07/2017"))
            {
                GboxService.Visible = false;
                GrdCreditNote.Columns[10].Visible = true;
                GrdCreditNote.Columns[11].Visible = true;
                GrdCreditNote.Columns[12].Visible = true;
            }
            else
            {
                GboxService.Visible = true;
                GrdCreditNote.Columns[10].Visible = false;
                GrdCreditNote.Columns[11].Visible = false;
                GrdCreditNote.Columns[12].Visible = false;
            }


            
        }
        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GCN";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtCreditNoteNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                Digit();
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {

                    if (TxtTotalDebit.Text == "") TxtTotalDebit.Text = "0.00";
                    if (TxtTotalCredit.Text == "") TxtTotalCredit.Text = "0.00";
                    if (Math.Round(Convert.ToDouble(TxtTotalDebit.Text), 2) != Math.Round(Convert.ToDouble(TxtTotalCredit.Text), 2))
                    {
                        MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                        return;
                    }

                    if (InnerGridChk() == false)
                    {
                        return;
                    }
                    if (StrAction == "Update")
                    {
                        if (MdlAuto.AccountEditable == 0)
                        {
                            if (ChkMovedBills(Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text), "CN") == false)
                            {
                                return;
                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    return;
                                }
                            }
                        }
                        else if (MdlAuto.AccountEditable == 1)
                        {

                            if (ChkMovedBills(Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text), "CN") == false)
                            {
                                if (SW.ChkAccountsValueUpdate(GrdAccount, PTotalDebit, ChkAccountCode, ChkByTo) == false)
                                {
                                    MessageBox.Show("Net Amount " + MdlAuto.Msgdata, SW.strCompanyName);
                                    return;
                                }

                                if (MessageBox.Show("you try to " + StrAction + " Already Moved details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    return;
                                }
                                else
                                {
                                    return;
                                }
                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    return;
                                }
                                else
                                {
                                    return;
                                }
                            }


                        }
                    }

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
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
        private bool ChkMovedBills(string voucherno, string Flag)
        {
            bool Moved = true;
            DataTable DtVoucherCount = new DataTable();
            DtVoucherCount = BL.AlreadyMovedvouchers(voucherno, Flag);

            if (DtVoucherCount.Rows.Count > 0)
            {
                MessageBox.Show("This Voucher Number Already Moved to  " + "" + DtVoucherCount.Rows[0]["UIName"].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Moved = false;
            }
            else
            {
                Moved = true;
            }
            return Moved;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdCreditNote.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    DtCost.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    DTP1.Enabled = true;
                    StrAction = "Save";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                   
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                int PYR;
                string pyrs;
                      PYR=  Int32.Parse(MdlAuto.StrAccYear.Substring(0, 4))-1;
                pyrs=PYR+"-"+MdlAuto.StrAccYear.Substring(0, 4);
                switch (_strOpt)
                {
                    


                    case "Customer":
                       // SW.SWComSearch("select  CustomerCode,CustomerName  from  ViwAllVendors  where CustomerType in('ARD','CUSTOMER','Location','Service Provider','DEALER')", "Customer", "CustomerCode", "CustomerName", this, "where", "Acc Code", "Acc Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select AccCode,AccName  from Tbl_Account  where MainGroup not in('INDIRECT EXPENSES','DIRECT EXPENSES') and isnull(inactivestatus,0)=0 and AccYear in ('" + MdlAuto.StrAccYear + "') ", "Customer", "AccCode", "AccName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
                    case "Itemcode":
                       // SW.SWComSearch("select  CustomerCode,CustomerName  from  ViwAllVendors  where CustomerType in('ARD','CUSTOMER','Location','Service Provider','DEALER')", "Customer", "CustomerCode", "CustomerName", this, "where", "Acc Code", "Acc Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       SW.SWComSearch("select distinct ItemCode,ItemName from tbl_itemhd where 1=1 ", "Itemcode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       break;
                   
                    case "ByAccount":
                       SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "' and isnull(inactivestatus,0)=0", "ByAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Invoice":
                        if (CmbAgnstRef.Text == "Against Debit")
                        {
                            //SW.SWComSearch("select distinct InvoiceNo,InvoiceDate,InvoiceAmount,Balance from ViwInvoiceReceipBal where Balance >0 AND CustomerCode='" + TxtCustomerCode.Text + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "InvoiceAmount", "Invoice Amount", "Balance", "Balance Amount", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select InvoiceNo,InvoiceDate,PartCode,VoucherNo from Viwbilldetailcreditnote1 where CustomerCode='" + TxtCustomerCode.Text + "'and AccYear in ('" + MdlAuto.StrAccYear + "',Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4)-1) +'-' + Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4))) ",
                                "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "PartCode", "Part Code", "VoucherNo", "Voucher No", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            //SW.SWComSearch("select distinct InvoiceNo,InvoiceDate,InvoiceAmount,Balance from ViwInvoiceReceipBal where Balance >0 AND CustomerCode='" + TxtCustomerCode.Text + "'", "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "InvoiceAmount", "Invoice Amount", "Balance", "Balance Amount", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select InvoiceNo,InvoiceDate,PartCode,PartName,Qty,Rate,Amount,GstPer from Viwbilldetailcreditnote where CustomerCode='" + TxtCustomerCode.Text + "'and AccYear in ('" + MdlAuto.StrAccYear + "',Convert(varchar(50),left('" + MdlAuto.StrAccYear + "',4)-1) +'-' + Convert(varchar(50),year(getdate()))) ",
                                "Invoice", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "PartCode", "Part Code", "PartName", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Location":
                         String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "TDSType":
                        SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDSType", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Credit":
                        string str = "select distinct a.CreditNoteNo,a.CreditNoteDate from Tbl_CreditNoteHt a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.CreditNoteDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        if (txtSLocCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.LocationCode=" + "'" + txtSLocCode.Text + "'";
                        }
                        if (txtCustCode.Text != "")
                        {
                            str = str + "and" + " " + "a.CustomerCode=" + "'" + txtCustCode.Text + "'";
                        }
                       SW.SWComSearch(str, "Credit", "a.CreditNoteNo", "a.CreditNoteDate", this, "where", "Credit Note No", "Credit Note Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Cust":
                        string str1 = "select distinct a.CustomerCode,a.CustomerName from Tbl_CreditNoteHt a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.CreditNoteDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                     
                        if (txtSLocCode.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + txtSLocCode.Text + "'";
                        }
                        if (TxtSCreditNoteNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.CreditNoteNo=" + "'" + TxtSCreditNoteNo.Text + "'";
                        }


                        SW.SWComSearch(str1, "Cust", "a.CustomerCode", "a.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Loct":
                        string str2 = "select distinct a.LocationCode,b.LocationName from Tbl_CreditNoteHt a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.CreditNoteDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSCreditNoteNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.CreditNoteNo=" + "'" + TxtSCreditNoteNo.Text + "'";
                        }
                        if (txtCustCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.CustomerCode=" + "'" + txtCustCode.Text + "'";
                        }


                        SW.SWComSearch(str2, "Loct", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "GSTPER":
                        SW.SWComSearch("select distinct TaxCode,Description,PerCentage from Tbl_TaxMaster where 1=1", "GSTPER", "TaxCode", "Description", this, "Where", "Tax Code", "Tax Description", "Desc", "PerCentage", "PerCentage", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PndLocationCode":
                        string str4 = "select distinct a.LocationCode,a.LocationName from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b,Tbl_CustomerHt c  where a.SalesReturnNo = b.SalesReturnNo and a.CustomerCode= c.CustomerCode";
                        //string str4 = "select distinct a.LocationCode,a.LocationName from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b where a.SalesReturnNo = b.SalesReturnNo ";
                        if (TxtSCustomerCode.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.CustomerCode=" + "'" + TxtSCustomerCode.Text + "'";
                        }
                        if (TxtSSalesReturnNo.Text != "Press F1 For Help")
                        {
                            str4 = str4 + "and" + " " + "a.SalesReturnNo=" + "'" + TxtSSalesReturnNo.Text + "'";
                        }

                        SW.SWComSearch(str4, "PndLocationCode", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PndCustomerCode":
                        //string str3 = "select distinct a.CustomerCode,c.CustomerName from  Tbl_SalesReturnHd a,Tbl_CustomerHt c where  a.CustomerCode= c.CustomerCode ";
                        //string str3 = "select distinct a.CustomerCode,c.CustomerName from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b,Tbl_CustomerHt c  where a.SalesReturnNo = b.SalesReturnNo and a.CustomerCode= c.CustomerCode";
                        string str3 = "    select a.CustomerCode,c.CustomerName from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b,Tbl_CustomerHt c where a.SalesReturnNo = b.SalesReturnNo and a.CustomerCode= c.CustomerCode ";
                        if (TxtSSalesReturnNo.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.SalesReturnNo=" + "'" + TxtSSalesReturnNo.Text + "'";
                        }
                        if (TxtSLocationCode.Text != "Press F1 For Help")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "PndCustomerCode", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "PndSalesReturn":
                        string str5 = "select distinct a.SalesReturnNo,a.SalesReturnDate from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b where a.SalesReturnNo = b.SalesReturnNo ";
                        //string str5 = "select distinct a.SalesReturnNo,a.SalesReturnDate from  Tbl_SalesReturnHd a,Tbl_SalesReturnDt b,Tbl_CustomerHt c  where a.SalesReturnNo = b.SalesReturnNo and a.CustomerCode= c.CustomerCode";
                        if (TxtSLocationCode.Text != "Press F1 For Help")
                        {
                            str5 = str5 + "and" + " " + "a.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        }
                        if (TxtSCustomerCode.Text != "Press F1 For Help")
                        {
                            str5 = str5 + "and" + " " + "a.CustomerCode=" + "'" + TxtSCustomerCode.Text + "'";
                        }

                        SW.SWComSearch(str5, "PndSalesReturn", "SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturnNo", "SalesReturn Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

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
     

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Customer":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        GrdCreditNote.Rows.Clear();
                        TxtTotalAmount.Clear();
                        TxtAmountInWords.Clear();
                        //dt.Rows.Clear();
                        //dt = BL.SelectNonAccountCreditNote(TxtCustomerCode.Text, "InvoiceBal", MdlAuto.StrAccYear, "", "", "", "");
                        //if (dt.Rows.Count > 0)
                        //{
                        //    for (int i = 0; i < dt.Rows.Count; i++)
                        //    {
                        //        GrdCreditNote.Rows.Add();
                        //        GrdCreditNote.Rows[i].Cells[0].Value = "Against Ref.";
                        //        GrdCreditNote.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                        //        GrdCreditNote.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                        //        GrdCreditNote.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                        //        GrdCreditNote.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                        //        GrdCreditNote.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                        //        GrdCreditNote.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                        //    }
                        //}
                       
                        //GrdAccount.Rows.Clear();
                        //GrdAccount.Rows.Add();
                        //GrdAccount.Rows[0].Cells[0].Value = "TO";
                        //GrdAccount.Rows[0].Cells[1].Value = TxtCustomerCode.Text;
                        //GrdAccount.Rows[0].Cells[2].Value = TxtCustomerName.Text;
                        //GrdAccount.Rows[0].Cells[3].Value = "0.00";
                        //GrdAccount.Rows[0].Cells[4].Value =TxtTotalAmount.Text;

                        break;

                    case "GSTPER":
                        int RowCount1 = GrdCreditNote.RowCount;
                        if ((GrdCreditNote.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            GrdCreditNote.Rows[RowCount1 - 1].Cells[14].Value = FrmView.ListSubVar1;
                           // GrdCreditNote.Rows[RowCount1 - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            //GrdCreditNote.CurrentRow.Cells[].Value = FrmView.listvar;
                            GrdCreditNote.CurrentRow.Cells[14].Value = FrmView.ListSubVar1;
                            
                        }
                        break;

                    case "PndLocationCode":
                        TxtSLocationCode.Text = FrmView.listvar;
                        TxtsLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "PndCustomerCode":
                        TxtSCustomerCode.Text = FrmView.listvar;
                        break;
                    case "PndSalesReturn":
                        TxtSSalesReturnNo.Text = FrmView.listvar;
                        break;

                    case "Credit":
                        TxtSCreditNoteNo.Text = FrmView.listvar;
                        break;

                    case "Loct":
                        txtSLocCode.Text = FrmView.listvar;
                        txtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Cust":
                        txtCustCode.Text = FrmView.listvar;
                        txtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "TDSType":
                        txtTdsTypeCode.Text = FrmView.listvar;
                        txtTdsTypeName.Text = FrmView.ListSubVar;
                        txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text)).ToString();
                        if (Convert.ToDouble(txtTds30kvalue.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtTds30kvalue.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtTdsAdvance.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtTdsAdvance.Text)).ToString();
                        }
                        if (Convert.ToDouble(txttransporter.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txttransporter.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtMaterial.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtMaterial.Text)).ToString();
                        }
                        if (Convert.ToDouble(txtOthers.Text) > 0)
                        {
                            txtTdsValue.Text = (Convert.ToDouble(TxtTotalAmount.Text) - Convert.ToDouble(txtOthers.Text)).ToString();
                        }
                        dt = BL.SelectExpenseJournal(TxtCustomerCode.Text, "Company", MdlAuto.StrAccYear, "", "", "");
                        if (dt.Rows.Count > 0)
                        {

                            if (dt.Rows[0]["Company"].ToString() != "")
                            {
                                if (dt.Rows[0]["Company"].ToString() == "Company")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentCompany", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Company"].ToString();
                                       
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Firm")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentFirm", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {

                                        TxtTDSPer.Text = dt1.Rows[0]["Firm"].ToString();
                                       
                                    }

                                }
                                else if (dt.Rows[0]["Company"].ToString() == "Individual")
                                {
                                    DataTable dt1 = new DataTable();
                                    dt1 = BL.SelectExpenseJournal(txtTdsTypeCode.Text, "TDSPercentIndividual", MdlAuto.StrAccYear, "", "", "");
                                    if (dt1.Rows.Count > 0)
                                    {
                                        TxtTDSPer.Text = dt1.Rows[0]["Individual"].ToString();
                                       
                                    }

                                }
                            }

                        }
                        //TxtTDSPer.Text = "2";
                      
                        break;

                    case "ByAccount":
                        int RowCount = GrdAccount.RowCount;
                        if ((GrdAccount.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 1))
                            {
                                RowCount = GrdAccount.RowCount;
                                GrdAccount.Rows.Add();
                                GrdAccount.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdAccount.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdAccount.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdAccount.CurrentCell = GrdAccount.Rows[RowCount - 1].Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdAccount, FrmView.listvar, 1))
                            {
                                RowCount = GrdAccount.RowCount;
                                GrdAccount.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdAccount.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdAccount.CurrentRow.Cells[3].Selected = true;
                                GrdAccount.CurrentCell = GrdAccount.CurrentRow.Cells[3];
                            }
                            else
                            {
                                MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                          case "Itemcode":

                        //int RowCountNew1 = GrdAccount.RowCount;
                        //if ((GrdCreditNote.CurrentCell.RowIndex + 1) == RowCountNew1)
                        //{
                            //if (SW.SWGridCheckReapted(GrdCreditNote, FrmView.listvar, 1))
                            //{
                                //RowCount = GrdAccount.RowCount;
                                GrdCreditNote.CurrentRow.Cells[6].Value = FrmView.listvar; //GrdCreditNote.CurrentRow.Cells[1].Value
                                GrdCreditNote.CurrentRow.Cells[7].Value = SW.SWGet_Name("itemname", "tbl_itemhd", "itemcode", FrmView.listvar);
                                //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[3].ReadOnly = true;


                           // }
                       // }
                        break;

                    case "Invoice":
                        int RowCountnew = GrdAccount.RowCount;
                        if ((GrdCreditNote.CurrentCell.RowIndex + 1) == RowCountnew)
                        {
                           if (SW.SWGridCheckReapted(GrdCreditNote, FrmView.listvar, 1))
                            {
                                if (CmbAgnstRef.Text == "Against Debit")
                                {
//                                    listvar   InvoiceNo  1
//ListSubVar InvoiceDate 2
//ListSubVar1  PartCode 6
//ListSubVar2 PartName 7
//ListSubVar3  Qty 8

//ListSubVar4   Rate 9
//ListSubVar5  GstPer 14



                                    RowCount = GrdAccount.RowCount;
                                    //GrdCreditNote.Rows.Add();
                                    GrdCreditNote.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                    GrdCreditNote.Rows[RowCount - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    GrdCreditNote.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                                    GrdCreditNote.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_Name("itemname", "tbl_itemhd", "itemcode", FrmView.ListSubVar1);
                                    GrdCreditNote.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar2;
                                    GrdCreditNote.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_NameThree("Qty", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);
                                    GrdCreditNote.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_NameThree("Rate", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);
                                    GrdCreditNote.Rows[RowCount - 1].Cells[10].Value = SW.SWGet_NameThree("Amount", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);

                                    //GrdCreditNote.Rows[RowCount - 1].Cells[13].Value = FrmView.ListSubVar5;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar4;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[14].Value = FrmView.ListSubVar5;

                                    //GrdCreditNote.Rows[RowCount - 1].Cells[10].Value = FrmView.ListSubVar5;
                                    GrdCreditNote.Rows[RowCount - 1].Cells[14].Value = SW.SWGet_NameThree("GstPer", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[15].Value = SW.SWGet_NameThree("CGst", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[16].Value = SW.SWGet_NameThree("SGst", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[17].Value = SW.SWGet_NameThree("IGst", "Viwbilldetailcreditnote1", "VoucherNo", FrmView.ListSubVar2, "CustomerCode", TxtCustomerCode.Text, "PartCode", FrmView.ListSubVar1);



                                    //GrdCreditNote.Rows[RowCount - 1].Cells[5].Selected = true;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[8].Value = "Debit";
                                    //GrdCreditNote.CurrentCell = GrdCreditNote.CurrentRow.Cells[6];
                                    GrdCreditNote.Rows[RowCount - 1].Cells[12].Value = "Debit";
                                }
                                else
                                {
                                    RowCount = GrdAccount.RowCount;
                                    //GrdCreditNote.Rows.Add();
                                    GrdCreditNote.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                    GrdCreditNote.Rows[RowCount - 1].Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[9].Value = FrmView.listvar;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[5].Selected = true;
                                    //GrdCreditNote.Rows[RowCount - 1].Cells[8].Value = "Debit";
                                    //GrdCreditNote.CurrentCell = GrdCreditNote.CurrentRow.Cells[6];
                                    GrdCreditNote.Rows[RowCount - 1].Cells[12].Value = "Debit";

                                    dt.Rows.Clear();
                                    dt = BL.SelectNonAccountCreditNote(FrmView.listvar, "SelectShowinvoice", FrmView.ListSubVar1, "", "", "", TxtCustomerCode.Text);
                                    if (dt.Rows.Count > 0)
                                    {

                                        //GrdCreditNote.Rows.Add();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[6].Value = dt.Rows[0]["PartCode"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[7].Value = dt.Rows[0]["PartName"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[8].Value = dt.Rows[0]["Qty"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[9].Value = dt.Rows[0]["Rate"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[10].Value = dt.Rows[0]["Amount"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[13].Value = dt.Rows[0]["VoucherNo"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[14].Value = dt.Rows[0]["GstPer"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[15].Value = dt.Rows[0]["CGst"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[16].Value = dt.Rows[0]["SGst"].ToString();
                                        //GrdCreditNote.Rows[RowCount - 1].Cells[17].Value = dt.Rows[0]["IGst"].ToString();


                                        GrdCreditNote.Rows[RowCount - 1].Cells[6].Value = dt.Rows[0]["PartCode"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[7].Value = dt.Rows[0]["PartName"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[8].Value = dt.Rows[0]["Qty"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[9].Value = dt.Rows[0]["Rate"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[10].Value = dt.Rows[0]["Amount"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[13].Value = dt.Rows[0]["VoucherNo"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[14].Value = dt.Rows[0]["GstPer"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[15].Value = dt.Rows[0]["CGst"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[16].Value = dt.Rows[0]["SGst"].ToString();
                                        GrdCreditNote.Rows[RowCount - 1].Cells[17].Value = dt.Rows[0]["IGst"].ToString();

                                    }

                                }
                            }
                            else
                            {
                                MessageBox.Show("Invoice No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdCreditNote, FrmView.listvar, 1))
                            {
                                RowCount = GrdAccount.RowCount;
                                GrdCreditNote.CurrentRow.Cells[1].Value = FrmView.listvar;
                                //GrdCreditNote.CurrentRow.Cells[9].Value = FrmView.listvar;
                                GrdCreditNote.CurrentRow.Cells[2].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                //GrdCreditNote.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                //GrdCreditNote.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                //GrdCreditNote.CurrentRow.Cells[5].Selected = true;
                                //GrdCreditNote.CurrentRow.Cells[8].Value = "Debit";
                                //GrdCreditNote.CurrentCell = GrdCreditNote.CurrentRow.Cells[6];
                                GrdCreditNote.CurrentRow.Cells[12].Value = "Debit";
              

                                dt.Rows.Clear();
                                dt = BL.SelectNonAccountCreditNote(FrmView.listvar, "SelectShowinvoice", "", "", "", "", TxtCustomerCode.Text);
                                if (dt.Rows.Count > 0)
                                {

                                    //GrdCreditNote.Rows.Add();
                                    GrdCreditNote.CurrentRow.Cells[6].Value = dt.Rows[0]["PartCode"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[7].Value = dt.Rows[0]["PartName"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[8].Value = dt.Rows[0]["Qty"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[9].Value = dt.Rows[0]["Rate"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[10].Value = dt.Rows[0]["Amount"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[13].Value = dt.Rows[0]["VoucherNo"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[14].Value = dt.Rows[0]["GstPer"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[15].Value = dt.Rows[0]["CGst"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[16].Value = dt.Rows[0]["SGst"].ToString();
                                    GrdCreditNote.CurrentRow.Cells[17].Value = dt.Rows[0]["IGst"].ToString();



                                }
                                
                            }
                            else
                            {
                                MessageBox.Show("Invoice No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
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

        private void FrmNonAccCreditNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSCreditNoteNo);
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdCreditNote);
                SW.SWRowHeaderNo(GrdSCreditNoteNo);
                SW.SWRowHeaderNo(GrdAccount);
                SW.SWRowHeaderNo(GrdCreditNote);

                SW.SWRowHeaderNo(GrdCostCenter);
                SW.SWRowHeaderNo(GrdCostCenter);

                SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCreditNoteDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                
                PnlCostCenter.Height = 391;

                cmbSeriveType.Items.Clear();
                dt = BL.SelectExpenseJournal("", "ServiceTax", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        cmbSeriveType.Items.Add(dt.Rows[i][0].ToString());
                    }
                }


                ////***Auto Complete
                //DataTable DtSelect = new DataTable();
                //DtSelect = BL.SelectNonAccountCreditNote("", "CustomerRefNoAutoComplete", "", "", "", "", "");
                //SW.SWSetAutoCompleteTextBox(TxtCustomerRefNo, DtSelect);
                ////*****//
                DTP1.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                CodeGen();
                //FillGrid();

                dtCreditDet.Columns.Add(new DataColumn("CreditNoteNo", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("SalesReturnDate", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("CustomerName", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("Select", typeof(string)));
                dtCreditDet.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtCost.Columns.Add(new DataColumn("CreditNoteNo", typeof(string)));
                DtCost.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("CostCenterCode", typeof(string)));
                DtCost.Columns.Add(new DataColumn("CostCenterName", typeof(string)));
                DtCost.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtCost.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtCost.Columns.Add(new DataColumn("SlNo", typeof(int)));

                txtTaxableValuePer.Text = "0.00";
                txtTaxableValue.Text = "0.00";
                txtProviderPer.Text = "0.00";
                txtProviderValue.Text = "0.00";
                txtRecipientPer.Text = "0.00";
                txtRecipientValue.Text = "0.00";
                CheckDate(SW.SWDateNow().ToString("dd/MM/yyyy"));
                TxtLocationCode.Focus();


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmNonAccCreditNote_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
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
                BtnCancel_Click("Cancel", e);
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

        private void FrmNonAccCreditNote_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCreditNoteNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCreditNoteNo.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                        //FrmNonAccCreditNote_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = true;
                        string Credit = Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value);
                        TxtCreditNoteNo.Text = Credit.ToString().Substring(6);
                        TxtCreditNoteDate.Text = Convert.ToDateTime(GrdSCreditNoteNo.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable(Credit, "SelectHd");
                        DisplayDtTable(Credit, "SelectDt");
                        DisplayAccountDtTable(Credit, "SelectAccountDt");
                        DisplayCostCenter(Credit, "SelectCostDt");
                        AccountTotalCal();
                        DataTable DTValue = new DataTable();
                        DTValue = BL.GetActualVoucherValue(Credit, "CREDIT NOTE");
                        if (DTValue.Rows.Count > 0)
                        {
                            ChkByTo = DTValue.Rows[0]["ByTo"].ToString();
                            ChkAccountCode = DTValue.Rows[0]["AccountCode"].ToString();
                            PTotalDebit = Convert.ToDouble(DTValue.Rows[0]["ValidAmount"].ToString());
                        }
                        else
                        {
                            PTotalDebit = 0;
                        }
                        
                        TbCtrlCreditNote.SelectedTab = Add;                        
                        SW.SWFormButtonStatus(this, "Update");
                        CmbAgnstRef.Enabled = false;
                    }
                    else if (GrdSCreditNoteNo.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                        //FrmNonAccCreditNote_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectNonAccountCreditNote(Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value), "Delete", "", "", "", "", "");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value), "GCN", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                //***Auto Complete
                                DataTable DtSelect = new DataTable();
                                DtSelect = BL.SelectNonAccountCreditNote("", "CustomerRefNoAutoComplete", "", "", "", "", "");
                                SW.SWSetAutoCompleteTextBox(TxtCustomerRefNo, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                    }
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

        public void DisplayHeaderTable(string CreditNoteNo, String Type)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();

                dt = BL.SelectNonAccountCreditNote(CreditNoteNo, "SelectHd", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtCreditNoteNo.Text = CreditNoteNo.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                    TxtCreditNoteDate.Text = Convert.ToDateTime(dt.Rows[0]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtCustomerCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtCustomerRefNo.Text = dt.Rows[0]["CustomerRefNo"].ToString();
                    TxtTotalAmount.Text = dt.Rows[0]["TotalAmount"].ToString();
                    TxtAmountInWords.Text = dt.Rows[0]["AmountInWords"].ToString();
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    txtGoodsValue.Text = dt.Rows[0]["GoodsValue"].ToString();
                    txtServiceValue.Text = dt.Rows[0]["ServiceValue"].ToString();
                    txtOtherValue.Text = dt.Rows[0]["OtherValue"].ToString();
                    cmbSeriveType.Text = dt.Rows[0]["ServiceType"].ToString();
                    txtTaxableValuePer.Text = dt.Rows[0]["TaxableValuePer"].ToString();
                    txtTaxableValue.Text = dt.Rows[0]["TaxableValueAmount"].ToString();
                    txtProviderPer.Text = dt.Rows[0]["ProviderValuePer"].ToString();
                    txtProviderValue.Text = dt.Rows[0]["ProviderValueAmount"].ToString();
                    txtRecipientPer.Text = dt.Rows[0]["RecipientPer"].ToString();
                    txtRecipientValue.Text = dt.Rows[0]["Recipientvalue"].ToString();
                    txtServiceTaxApplicable.Text = dt.Rows[0]["ServiceTaxYesNo"].ToString();
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dt.Rows[0]["CancelReason"].ToString();
                    cmbtds.Text = dt.Rows[0]["TDSYN"].ToString();
                    txtTdsTypeCode.Text = dt.Rows[0]["TDSTypeCode"].ToString();
                    txtTdsTypeName.Text = dt.Rows[0]["TDSTypeName"].ToString();
                    TxtTDSPer.Text = dt.Rows[0]["TDSPer"].ToString();
                    TxtTDSAmt.Text = dt.Rows[0]["TDSAmount"].ToString();
                    txtTdsValue.Text = dt.Rows[0]["TDSValue"].ToString();
                    txtTds30kvalue.Text = dt.Rows[0]["Below30000PerAnnum"].ToString();
                    txtTdsAdvance.Text = dt.Rows[0]["TDSDeducted"].ToString();
                    txttransporter.Text = dt.Rows[0]["TransPorter"].ToString();
                    txtMaterial.Text = dt.Rows[0]["Material"].ToString();
                    txtOthers.Text = dt.Rows[0]["Others"].ToString();
                    txtReimbursement.Text = dt.Rows[0]["TDSReimbursement"].ToString();
                    CmbAgnstRef.Text = dt.Rows[0]["AgainsReference"].ToString();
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


        public void DisplayDtTable(string CreditNoteNo, String Type)
        {
            try
            {
                GrdCreditNote.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                //string CreditNoteNo = Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value);
                dt = BL.SelectNonAccountCreditNote(CreditNoteNo, "SelectDt", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdCreditNote.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCreditNote.Rows.Add();
                        GrdCreditNote.Rows[i].Cells[0].Value = dt.Rows[i]["AgainstRef"].ToString();
                        GrdCreditNote.Rows[i].Cells[1].Value = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdCreditNote.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdCreditNote.Rows[i].Cells[3].Value = dt.Rows[i]["InvoiceAmount"].ToString();
                        GrdCreditNote.Rows[i].Cells[4].Value = dt.Rows[i]["BalanceAmount"].ToString();
                        GrdCreditNote.Rows[i].Cells[5].Value = Convert.ToInt16(dt.Rows[i]["SelectCheck"].ToString());
                        GrdCreditNote.Rows[i].Cells[10].Value = dt.Rows[i]["CreditAmount"].ToString();
                        GrdCreditNote.Rows[i].Cells[11].Value = dt.Rows[i]["Balance"].ToString();
                        GrdCreditNote.Rows[i].Cells[12].Value = dt.Rows[i]["CrDr"].ToString();
                        GrdCreditNote.Rows[i].Cells[13].Value = dt.Rows[i]["VoucherNo"].ToString();

                        GrdCreditNote.Rows[i].Cells[6].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdCreditNote.Rows[i].Cells[7].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdCreditNote.Rows[i].Cells[8].Value = dt.Rows[i]["Qty"].ToString();
                        GrdCreditNote.Rows[i].Cells[9].Value = dt.Rows[i]["Rate"].ToString();

                        GrdCreditNote.Rows[i].Cells[14].Value = dt.Rows[i]["GSTPercentage"].ToString();
                        GrdCreditNote.Rows[i].Cells[15].Value = dt.Rows[i]["CGST"].ToString();
                        GrdCreditNote.Rows[i].Cells[16].Value = dt.Rows[i]["SGST"].ToString();
                        GrdCreditNote.Rows[i].Cells[17].Value = dt.Rows[i]["IGST"].ToString();

                    }
                }
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayAccountDtTable(string CreditNoteNo, String Type)
        {
            try
            {
                GrdAccount.Rows.Clear();
                //string CreditNoteNo = Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value);
                dt = BL.SelectNonAccountCreditNote(CreditNoteNo, "SelectAccountDt", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdAccount.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdAccount.Rows.Add();
                        GrdAccount.Rows[i].Cells[0].Value = dt.Rows[i]["ByTo"].ToString();
                        GrdAccount.Rows[i].Cells[1].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdAccount.Rows[i].Cells[2].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdAccount.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                        GrdAccount.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
                    }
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


        public void DisplayCostCenter(string CreditNoteNo, String Type)
        {
            try
            {
                //string CreditNoteNo = Convert.ToString(GrdSCreditNoteNo.CurrentRow.Cells[0].Value);
                DtCost = BL.SelectNonAccountCreditNote(CreditNoteNo, "SelectCostDt", "", "", "", "", "");
               
                
             }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                //GrdSCreditNoteNo.Rows.Clear();
                dt = BL.SelectNonAccountCreditNote("", "FillGrid", MdlAuto.StrAccYear, "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdSCreditNoteNo.AutoGenerateColumns = false;
                    GrdSCreditNoteNo.DataSource = dt;
                    SW.SWRowHeaderNo(GrdSCreditNoteNo);
                }
                else
                {
                    GrdSCreditNoteNo.AutoGenerateColumns = false;
                    GrdSCreditNoteNo.DataSource = dt;
                    GrdSCreditNoteNo.Refresh();
                }
                    /*for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCreditNoteNo.Rows.Add();
                        GrdSCreditNoteNo.Rows[i].Cells[0].Value = dt.Rows[i]["CreditNoteNo"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCreditNoteNo.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                    }*/
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            try
            {
                //GrdSCreditNoteNo.Rows.Clear();
                dt = BL.SelectNonAccountCreditNote("", "FillGrid1", MdlAuto.StrAccYear, "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdSCreditNoteNo.AutoGenerateColumns = false;
                    GrdSCreditNoteNo.DataSource = dt;
                    SW.SWRowHeaderNo(GrdSCreditNoteNo);
                }
                else
                {
                    GrdSCreditNoteNo.AutoGenerateColumns = false;
                    GrdSCreditNoteNo.DataSource = dt;
                    GrdSCreditNoteNo.Refresh();
                }
                   /* for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCreditNoteNo.Rows.Add();
                        GrdSCreditNoteNo.Rows[i].Cells[0].Value = dt.Rows[i]["CreditNoteNo"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCreditNoteNo.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                        GrdSCreditNoteNo.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                    }*/
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCreditNote_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCreditNote, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                    {
                        if (GrdCreditNote.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Invoice");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                    }
                    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "New Ref.")
                    {

                        if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                        {
                            Callsearch("GSTPER");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                        else if (GrdCreditNote.CurrentCell.ColumnIndex == 6)
                        {
                            Callsearch("Itemcode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (CmbAgnstRef.Text == "Against Debit")
                {
                    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                    {
                        if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                        {
                            Callsearch("GSTPER");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdCreditNote);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCreditNote.Rows.Insert(GrdCreditNote.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCreditNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCreditNote_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
                SubTotal();
                Validateds();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TbCtrlCreditNote_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlCreditNote.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdCreditNote.Rows.Clear();
                    GrdAccount.Rows.Clear();
                    FillGrid1();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    Watermark();
                    SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdCreditNote.Rows.Clear();
                        GrdAccount.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        StrAction = "Save";
                    }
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCreditNoteNo.Clear();
                txtSLocCode.Clear();
                txtLocName.Clear();
                txtCustCode.Clear();
                txtCustName.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }
                Watermark();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCreditNoteNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Credit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void TxtSCreditNoteNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Credit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void TxtSCreditNoteNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSCreditNoteNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCreditNoteNo.Text == "Press F1 For Help")
                {
                    TxtSCreditNoteNo.Text = "";
                    TxtSCreditNoteNo.ForeColor = Color.Black;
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

        private void TxtSCreditNoteNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCreditNoteNo.Text.Length == 0)
                {
                    TxtSCreditNoteNo.Text = "Press F1 For Help";
                    TxtSCreditNoteNo.ForeColor = Color.LightGray;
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

        private void TxtTotalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtTotalAmount.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Amtwords;
                Amtwords = SW.SWAmtToWord(Convert.ToString(TxtTotalAmount.Text));
                TxtAmountInWords.Text = Amtwords.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }       

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtCreditNoteDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                CodeGennew();
                CheckDate(TxtCreditNoteDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCreditNoteNo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCreditNoteNo);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCreditNoteNo_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCreditNoteNo);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt ("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
                        }
                    }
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
                        }
                    }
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        //TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                //TxtFrom.Focus();
                            }
                        }
                    }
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        //TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSCreditNoteNo.Text == "")
            //                {
            //                    dt = BL.SelectCreditNote("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                else if (TxtSCreditNoteNo.Text != "")
            //                {
            //                    dt = BL.SelectCreditNote(TxtSCreditNoteNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                GrdSCreditNoteNo.Rows.Clear();
            //                if (dt.Rows.Count>0)
            //                {
            //                    for(int i=0;i<dt.Rows.Count;i++)
            //                    {
            //                        GrdSCreditNoteNo.Rows.Add();
            //                        GrdSCreditNoteNo.Rows[i].Cells[0].Value = dt.Rows[i]["CreditNoteNo"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCreditNoteNo.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
            //                    }
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                      //  TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        //TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtFrom.Text.Length == 10)
            //            {
            //                if (TxtSCreditNoteNo.Text == "")
            //                {
            //                    dt = BL.SelectCreditNote("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                else if (TxtSCreditNoteNo.Text != "")
            //                {
            //                    dt = BL.SelectCreditNote(TxtSCreditNoteNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
            //                }
            //                GrdSCreditNoteNo.Rows.Clear();
            //                if (dt.Rows.Count > 0)
            //                {
            //                    for (int i = 0; i < dt.Rows.Count; i++)
            //                    {
            //                        GrdSCreditNoteNo.Rows.Add();
            //                        GrdSCreditNoteNo.Rows[i].Cells[0].Value = dt.Rows[i]["CreditNoteNo"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdSCreditNoteNo.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
            //                        GrdSCreditNoteNo.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
            //                    }
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblCustomerHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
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

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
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

        private void TxtCustomerCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblCustomerHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.ShowDialog(this);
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

        private void TxtSCreditNoteNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Credit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.ShowDialog(this);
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
       
        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
              if (TxtCustomerCode.Text != "" ||TxtCustomerName.Text != "")
              
              {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == null)
                    {
                       
                        GrdAccount.CurrentRow.Cells[1].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[2].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                     
                        GrdAccount.CurrentRow.Cells[1].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[2].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                    }
                }
                
                
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && GrdAccount.CurrentRow.Cells[0].Value != null)
                {
                    string firstcell = null;
                    firstcell = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                    if (!string.IsNullOrEmpty(firstcell))
                    {
                        if (firstcell == "BY" || firstcell == "by")
                        {
                            MessageBox.Show("Invalid Entry. Entry must start with TO", SW.strCompanyName);
                            GrdAccount.CurrentRow.Cells[0].Value = "";
                            return;
                        }
                    }
                    int count = 0;
                    int count1 = 0;
                    double sum = 0;
                    count = GrdAccount.Rows.Count;
                    string[] str = new string[count - 1];
                    for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                    {
                        str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                    }
                    for (int intj = 0; intj <= str.Length - 1; intj++)
                    {
                        if (str[intj] == "TO" || str[intj] == "to")
                        {
                            count1 = count1 + 1;
                        }
                        if (count1 > 1)
                        {
                            MessageBox.Show("There is only one TO");
                            GrdAccount.CurrentRow.Cells[0].Value = "";
                        }
                    }


                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "to")
                    {
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                    {
                        GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                        GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                    }

                    string ASTR = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                    Array.Clear(str, 0, str.Length);

                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                    {
                        for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                        {
                            sum = Math.Round(sum,2) + Convert.ToDouble(GrdAccount.Rows[intk].Cells[3].Value);
                            if (Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value)!= null)
                            {
                                if (Convert.ToDouble(Math.Round(sum,2)) > Convert.ToDouble(TxtTotalAmount.Text))
                                {
                                    MessageBox.Show("Debit Not Greater Then Credit",SW.strCompanyName);
                                    GrdAccount.CurrentRow.Cells[3].Value = "";
                                }
                            }
                        }
                    }

                   if (GrdAccount.CurrentCell.ColumnIndex == 1)
                    {
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                        {
                            LblGrdF1Help.Visible = true;
                        }
                    }
                    else
                    {
                        LblGrdF1Help.Visible = false;
                    }
                }
                LblAccF3Insert.Visible = true;
                if (GrdCreditNote.RowCount > 1)
                {
                    LblAccF2Delete.Visible = true;
                }
                else
                {
                    LblAccF2Delete.Visible = false;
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

        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "to")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = true;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = false;
                }
                else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }

                string firstcell = null;
                firstcell = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                if (!string.IsNullOrEmpty(firstcell))
                {
                    if (firstcell == "BY" || firstcell == "by")
                    {
                        MessageBox.Show("Invalid Entry. Entry must start with TO", SW.strCompanyName);
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                        return;
                    }
                }

                int count = 0;
                int count1 = 0;
                double sum = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }
                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "TO")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one TO");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "TO" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "to")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }
                else if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    GrdAccount.CurrentRow.Cells[4].ReadOnly = true;
                }

                string ASTR = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                Array.Clear(str, 0, str.Length);

                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "by")
                {
                    for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                    {
                        sum = Math.Round(sum, 2) + Convert.ToDouble(GrdAccount.Rows[intk].Cells[3].Value);
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value) != null)
                        {
                            if (Convert.ToDouble(Math.Round(sum, 2)) > Convert.ToDouble(TxtTotalAmount.Text))
                            {
                                MessageBox.Show("Debit Not Greater Then Credit", SW.strCompanyName);
                                GrdAccount.CurrentRow.Cells[3].Value = "";
                            }
                        }
                    }
                    //GrdAccount.CurrentRow.Cells[4].Value = sum;
                    LblAccF3Insert.Visible = false;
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

        private void GrdAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {                
                SW.SWRowHeaderNo(GrdAccount);                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value).ToUpper() == "BY" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value)!="")
                {
                    if (GrdAccount.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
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

        private void GrdAccount_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {                
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAccount, 1, 13);
                }               
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdAccount);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAccount.Rows.Insert(GrdAccount.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAccount);

                if (GrdAccount.CurrentCell.ColumnIndex == 0)
                {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "B " || Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "b ")
                    {
                        GrdAccount.CurrentRow.Cells[0].Value = "BY";
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "")
                    {                      
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                        //GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    }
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

        private void GrdAccount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY" && Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ByAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.ShowDialog(this);
                    //GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                }

                string firstcell = null;
                firstcell = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);

                if (!string.IsNullOrEmpty(firstcell))
                {
                    firstcell.ToUpper();
                }

                if (firstcell == "BY")
                {
                    MessageBox.Show("Invalid Entry. Entry must start with TO", SW.strCompanyName);
                    GrdAccount.CurrentRow.Cells[0].Value = "";
                }
                int count = 0;
                int count1 = 0;
                double sum = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }

                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "TO")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one TO");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }
                string ASTR = Convert.ToString(GrdAccount.Rows[0].Cells[0].Value);
                Array.Clear(str, 0, str.Length);

                if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) == "BY")
                {
                    for (int intk = 0; intk <= GrdAccount.Rows.Count - 2; intk++)
                    {
                        sum = Math.Round(sum, 2) + Convert.ToDouble(GrdAccount.Rows[intk].Cells[3].Value);
                        if (Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value) != "" && Convert.ToString(GrdAccount.CurrentRow.Cells[3].Value) != null)
                        {
                            if (Convert.ToDouble(Math.Round(sum, 2)) > Convert.ToDouble(TxtTotalAmount.Text))
                            {
                                MessageBox.Show("Debit Not Greater Then Credit", SW.strCompanyName);
                                GrdAccount.CurrentRow.Cells[3].Value = "";
                            }
                        }
                    }
                    //GrdAccount.CurrentRow.Cells[4].Value = sum;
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

        private void GrdAccount_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAccount.Rows.Count > 1)
                {
                    int r = GrdAccount.RowCount;
                    allow = Convert.ToString(GrdAccount.Rows[r - 2].Cells[3].Value);
                }
                if ((Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "") && (GrdAccount.CurrentRow.Cells[0].Value != null))
                {
                    GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                    string status = Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value);
                    if (status == "TO" || status == "to")
                    {
                        GrdAccount.CurrentRow.Cells[1].Value = TxtCustomerCode.Text;
                        GrdAccount.CurrentRow.Cells[2].Value = TxtCustomerName.Text;
                        GrdAccount.CurrentRow.Cells[4].Value = TxtTotalAmount.Text;
                    }
                }
                AccountTotalCal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdAccount.Columns[e.ColumnIndex].Selected = false;
                            GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO")
                            {
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdAccount.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            }
                        }
                    }
                }
                int count = 0;
                int count1 = 0;
                count = GrdAccount.Rows.Count;
                string[] str = new string[count - 1];
                for (int inti = 0; inti <= GrdAccount.RowCount - 2; inti++)
                {
                    str[inti] = Convert.ToString(GrdAccount.Rows[inti].Cells[0].Value);
                }
                for (int intj = 0; intj <= str.Length - 1; intj++)
                {
                    if (str[intj] == "TO")
                    {
                        count1 = count1 + 1;
                    }
                    if (count1 > 1)
                    {
                        MessageBox.Show("There is only one TO");
                        GrdAccount.CurrentRow.Cells[0].Value = "";
                    }
                }
                Array.Clear(str, 0, str.Length);
            }

            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCreditNote_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCreditNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void SubTotal()
        //{
        //    try
        //    {
        //        Double  _GridAmount, _TotalAmt = 0;
              
        //        for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
        //        {
        //            if (Convert.ToString(GrdCreditNote.Rows[i].Cells[0].Value) == "New Ref." )
        //            {
        //                GrdCreditNote.Rows[i].Cells[2].Value = TxtCreditNoteDate.Text;
        //                if (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value) > 0)
        //                {
        //                    GrdCreditNote.Rows[i].Cells[4].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
        //                    GrdCreditNote.Rows[i].Cells[5].Value = true;
        //                    GrdCreditNote.Rows[i].Cells[6].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
        //                    GrdCreditNote.Rows[i].Cells[7].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
        //                    GrdCreditNote.Rows[i].Cells[8].Value = "Credit";
        //                }
        //            }
                    
        //            _GridAmount = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[6].Value);
        //            GrdCreditNote.Rows[i].Cells[6].Value = _GridAmount;
        //            _TotalAmt = _TotalAmt + _GridAmount;

        //        }
        //        TxtTotalAmount.Text = (_TotalAmt.ToString());
        //        Digit();
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        private void Caltotal()
        {
            try
            {

                Double _Qty, _Rate, _Amount, _Amount1,_GridAmount, _TotAmt;
                _TotAmt = 0;

                Double _TotalAmt, GST, GST1, CGST, SGST, IGST, UTGST; _Amount1 = 0;
                _Amount = 0; _TotalAmt = 0; GST = 0; GST1 = 0; CGST = 0; SGST = 0; IGST = 0; UTGST = 0;

                if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "New Ref.")
                {
                    for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
                    {
                        _Qty = Convert.ToDouble(GrdCreditNote.Rows[i].Cells["Quantity"].Value);
                        _Rate = Convert.ToDouble(GrdCreditNote.Rows[i].Cells["Rate"].Value);
                        _Amount = Convert.ToDouble(_Qty * _Rate);

                        GrdCreditNote.Rows[i].Cells["CreditAmountnew"].Value = Convert.ToDouble(_Amount);

                        _Amount1 = _Amount1 + _Amount;
                        if (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) > 0.00)
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            }
                            if (TxtCustomerCode.Text != "")
                            {
                                VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtCustomerCode.Text);
                            }
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value);
                            }
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = 0.00;
                        }
                        GrdCreditNote.Rows[i].Cells[15].Value = (_Amount * GST) / 100;
                        GrdCreditNote.Rows[i].Cells[16].Value = (_Amount * GST) / 100;
                        GrdCreditNote.Rows[i].Cells[17].Value = (_Amount * GST1) / 100;

                        CGST = CGST + (_Amount * GST) / 100;
                        SGST = SGST + (_Amount * GST) / 100;
                        IGST = IGST + (_Amount * GST1) / 100;
                        UTGST = 0.00;
                      

                        TxtTotalAmount.Text = Convert.ToString(_Amount1 + CGST + SGST + IGST);

                    }
                }
                else
                {
                    for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
                    {

                        _Rate = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[9].Value);

                        _Qty = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[8].Value);

                        _Amount = Convert.ToDouble(_Qty * _Rate);

                        GrdCreditNote.Rows[i].Cells[10].Value = Convert.ToDouble(_Amount);

                        _Amount1 = _Amount1 + _Amount;
                        if (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) > 0.00)
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                            }
                            if (TxtCustomerCode.Text != "")
                            {
                                VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtCustomerCode.Text);
                            }
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value);
                            }
                        }
                        else
                        {
                            GST = 0.00;
                            GST1 = 0.00;
                        }
                        GrdCreditNote.Rows[i].Cells[15].Value = (_Amount * GST) / 100;
                        GrdCreditNote.Rows[i].Cells[16].Value = (_Amount * GST) / 100;
                        GrdCreditNote.Rows[i].Cells[17].Value = (_Amount * GST1) / 100;

                        CGST = CGST + (_Amount * GST) / 100;
                        SGST = SGST + (_Amount * GST) / 100;
                        IGST = IGST + (_Amount * GST1) / 100;
                        UTGST = 0.00;
                        TxtTotalAmount.Text = Convert.ToDouble(_Amount1 + CGST + SGST + IGST).ToString("F2"); 

                    }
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


        private void Caldebit()
        {
            try
            {
                if (CmbAgnstRef.Text == "Against Debit")
                {

                    Double  _Rate, _Amount1, _GridAmount, _TotAmt;
                    _TotAmt = 0;


                    Double _TotalAmt, GST, GST1, CGST, SGST, IGST, UTGST; _Amount1 = 0;
                    GST = 0; GST1 = 0; CGST = 0; SGST = 0; IGST = 0; UTGST = 0;

                    if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {

                        for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
                        {

                            _Rate = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[10].Value);

                         //   _Qty = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[8].Value);

                         //   _Amount = Convert.ToDouble(_Qty * _Rate);

                        //    GrdCreditNote.Rows[i].Cells[10].Value = Convert.ToDouble(_Amount);

                            _Amount1 = _Amount1 + _Rate;
                            if (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) > 0.00)
                            {
                                if (TxtLocationCode.Text != "")
                                {
                                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                }
                                if (TxtCustomerCode.Text != "")
                                {
                                    VState = SW.SWGet_Name("State1", "ViwAllvendors", "customercode", TxtCustomerCode.Text);
                                }
                                if (LState == VState)
                                {
                                    GST = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value) / 2;
                                    GST1 = 0.00;
                                }
                                else
                                {
                                    GST = 0.00;
                                    GST1 = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[14].Value);
                                }
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = 0.00;
                            }
                            GrdCreditNote.Rows[i].Cells[15].Value = (_Rate * GST) / 100;
                            GrdCreditNote.Rows[i].Cells[16].Value = (_Rate * GST) / 100;
                            GrdCreditNote.Rows[i].Cells[17].Value = (_Rate * GST1) / 100;

                            CGST = CGST + (_Rate * GST) / 100;
                            SGST = SGST + (_Rate * GST) / 100;
                            IGST = IGST + (_Rate * GST1) / 100;
                            UTGST = 0.00;
                            TxtTotalAmount.Text = Convert.ToString(_Amount1 + CGST + SGST + IGST);

                        }
                    }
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




        private void SubTotal()
        {
            try
            {
                Double _TotalAmt = 0;
                Double dblTotal = 0, CGST = 0, SGST = 0, IGST=0,CrTotal = 0;


            //    for (int i = 0; i < GrdCreditNote.RowCount - 1; i++)
            //    {
            //        if (Convert.ToString(GrdCreditNote.Rows[i].Cells[0].Value) == "New Ref.")
            //        {
            //            GrdCreditNote.Rows[i].Cells[2].Value = TxtCreditNoteDate.Text;
            //            GrdCreditNote.Rows[i].Cells[4].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
            //            GrdCreditNote.Rows[i].Cells[5].Value = true;
            //            GrdCreditNote.Rows[i].Cells[10].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
            //            GrdCreditNote.Rows[i].Cells[11].Value = Convert.ToDouble(GrdCreditNote.Rows[i].Cells[3].Value);
            //            GrdCreditNote.Rows[i].Cells[12].Value = "Credit";
            //        }

            //        //if (!string.IsNullOrEmpty(Convert.ToString(GrdCreditNote.Rows[i].Cells[8].Value)) && Convert.ToString(GrdCreditNote.Rows[i].Cells[0].Value) == "New Ref.")
            //       //if (Convert.ToBoolean(GrdCreditNote.Rows[i].Cells[5].Value)==true)
            //       // {
            //            _TotalAmt = _TotalAmt + (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[10].Value));

            //            CGST = CGST + (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[15].Value));
            //            SGST = SGST + (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[16].Value));
            //            IGST = IGST + (Convert.ToDouble(GrdCreditNote.Rows[i].Cells[17].Value));

            //            //GrdCreditNote.Rows[i].Cells[15].Value = (_Amount * GST) / 100;
            //            //GrdCreditNote.Rows[i].Cells[16].Value = (_Amount * GST) / 100;
            //            //GrdCreditNote.Rows[i].Cells[17].Value = (_Amount * GST1) / 100;
            //        //}


            //    }
            //    TxtTotalAmount.Text = Convert.ToString(_TotalAmt + CGST + SGST + IGST);
            //    Digit();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void Validateds()
        {
            try
            {
                //double BALANCE = 0;
                //double CREDIT = 0;

                //for (int intk = 0; intk <= GrdCreditNote.Rows.Count - 2; intk++)
                //{
                //    BALANCE = BALANCE + Convert.ToDouble(GrdCreditNote.Rows[intk].Cells[2].Value);
                //    CREDIT = CREDIT + Convert.ToDouble(GrdCreditNote.Rows[intk].Cells[3].Value);
                //    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[3].Value) != "" && Convert.ToString(GrdCreditNote.CurrentRow.Cells[3].Value) != null)
                //    {
                //        if (Convert.ToDouble(CREDIT) > Convert.ToDouble(BALANCE))
                //        {
                //            MessageBox.Show("Credit Amount Should not Be Greater Then Balance Amount", SW.strCompanyName);
                //            GrdCreditNote.CurrentRow.Cells[3].Value = "";

                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdCreditNote_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
                SubTotal();
                Validateds();


                if (!string.IsNullOrEmpty(Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value)))
                {
                    if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[1].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[2].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[3].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[7].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[8].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[9].ReadOnly = true;

                    }
                    else
                    {
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[1].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[2].ReadOnly = false;
                    //    GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[3].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[7].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[8].ReadOnly = false;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[9].ReadOnly = false;

                    }

                }
                if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "New Ref.")
                {
                    
                        Caltotal();
                }
                if (CmbAgnstRef.Text == "Against Debit")
                {
                    if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {

                        Caltotal();
                        Caldebit();
                    }
                }
                if (e.ColumnIndex == 8)
                {
                    Caltotal();
                }
                if (e.ColumnIndex == 9)
                {
                    Caltotal();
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

        private void GrdCreditNote_Validated(object sender, EventArgs e)
        {
            try
            {
                SubTotal();
                Validateds();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCreditNoteDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_CreditNoteHt", "CreditNoteDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "LocationCode",TxtLocationCode.Text);
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtCreditNoteDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtCreditNoteDate.Text = "";
                            MessageBox.Show("Invalid Date");
                        }
                    }
                }
                CheckDate(TxtCreditNoteDate.Text);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_CreditNoteHt", "CreditNoteDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtCreditNoteDate.Text).ToString("yyMM"), "LocationCode",TxtLocationCode.Text);
                if (Convert.ToDateTime(TxtCreditNoteDate.Text) < Convert.ToDateTime(strmaxdate))
                {
                    TxtCreditNoteDate.Text = "";
                    MessageBox.Show("Invalid Date");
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

        private void FrmNonAccCreditNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Credit Note", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Credit Note", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void ChkCancel_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCancel.Checked == true)
                {
                    TxtCancelReason.Tag = "S Cancel Reaason";
                }
                else
                {
                    TxtCancelReason.Tag = "";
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

        private void GrdCreditNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                {
                    if (GrdCreditNote.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }

                }
                if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "New Ref.")
                {

                    if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                    {
                        Callsearch("GSTPER");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdCreditNote.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
                }
                if (CmbAgnstRef.Text == "Against Debit")
                {
                    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                    {
                        if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                        {
                            Callsearch("GSTPER");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                    }
                }


                if (!string.IsNullOrEmpty(Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value)))
                {
                    if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                    {
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[1].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[2].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[3].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[7].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[8].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[9].ReadOnly = true;

                    }
                    else
                    {
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[1].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[2].ReadOnly = false;
                       // GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[3].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[5].ReadOnly = false;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].ReadOnly = true;
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[7].ReadOnly = true;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[8].ReadOnly = false;
                        //GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[9].ReadOnly = false;

                    }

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

        private void GrdCreditNote_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                {

                    if (GrdCreditNote.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
                    //else if (GrdCreditNote.CurrentCell.ColumnIndex == 6)
                    //{
                    //    Callsearch("Itemcode");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    //    FrmV.ShowDialog(this);
                    //}
                }
                if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "New Ref.")
                {

                    if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                    {
                        Callsearch("GSTPER");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
                    else if (GrdCreditNote.CurrentCell.ColumnIndex == 6)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                    }
                }
                if (CmbAgnstRef.Text == "Against Debit")
                {
                    if (Convert.ToString(GrdCreditNote.CurrentRow.Cells[0].Value) == "Against Ref.")
                    {
                        if (GrdCreditNote.CurrentCell.ColumnIndex == 14)
                        {
                            Callsearch("GSTPER");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                            FrmV.ShowDialog(this);
                        }
                    }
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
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

        private void TxtCustomerCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            CodeGen();
        }

        private void cmbSeriveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            dt = BL.SelectExpenseJournal(cmbSeriveType.Text, "ServiceTaxPercentage", MdlAuto.StrAccYear, "", "", "");
            if (txtServiceValue.Text != "")
            {
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["AttServiceTax"].ToString() != "")
                    {
                        txtTaxableValuePer.Text = Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()).ToString();
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text) * Convert.ToDouble(dt.Rows[0]["AttServiceTax"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtTaxableValuePer.Text = "0.00";
                        txtTaxableValue.Text = (Convert.ToDouble(txtServiceValue.Text)).ToString();
                    }
                    if (dt.Rows[0]["Provider"].ToString() != "")
                    {
                        txtProviderPer.Text = Convert.ToDouble(dt.Rows[0]["Provider"].ToString()).ToString();
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Provider"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtProviderPer.Text = "0.00";
                        txtProviderValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }
                    if (dt.Rows[0]["Receipent"].ToString() != "")
                    {
                        txtRecipientPer.Text = Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()).ToString();
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * Convert.ToDouble(dt.Rows[0]["Receipent"].ToString()) / 100).ToString();
                    }
                    else
                    {
                        txtRecipientPer.Text = "0.00";
                        txtRecipientValue.Text = (Convert.ToDouble(txtTaxableValue.Text) * 0).ToString();
                    }

                }
            }
        }

        private void GrdCreditNote_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdCreditNote.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 1)
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[10].Value = GrdCreditNote.Rows[e.RowIndex].Cells[4].Value;
                    GrdCreditNote.Rows[e.RowIndex].Cells[11].Value = (Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[10].Value));
                }
                else
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[10].Value = "0.00";
                }

            }

            if (e.ColumnIndex == 5)
            {
                GrdCreditNote.Rows[e.RowIndex].Cells[10].Value = GrdCreditNote.Rows[e.RowIndex].Cells[4].Value;
                SubTotal();
            }
        }

        private void txtTdsTypeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("TDSType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtTdsTypeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);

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

        private void txtTdsTypeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("TDSType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                    e.Handled = true;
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

        private void GrdCreditNote_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 10)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdCreditNote.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 1)
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[11].Value = (Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[10].Value));
                }
                else
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[10].Value = "0.00";
                }
            }
            if (e.ColumnIndex == 1)
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", TxtCustomerCode.Text, "", GrdCreditNote.CurrentRow.Cells[1].Value.ToString());
                if (Dt.Rows.Count > 0)
                {
                    MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                    GrdCreditNote.CurrentRow.Cells[1].Value = "";
                }

            }
            if (e.ColumnIndex == 8)
            {
                Caltotal();
            }
            if (e.ColumnIndex == 9)
            {
                Caltotal();
            }
            if (CmbAgnstRef.Text == "Against Debit")
            {
                if (Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[0].Value) == "Against Ref.")
                {


                    Caldebit();
                }
            }


        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void txtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Loct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void txtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtSLocCode.Text == "Press F1 For Help")
                {
                    txtSLocCode.Text = "";
                    txtSLocCode.ForeColor = Color.Black;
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

        private void txtSLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtSLocCode.Text.Length == 0)
                {
                    txtSLocCode.Text = "Press F1 For Help";
                    txtSLocCode.ForeColor = Color.LightGray;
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

        private void txtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Loct");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void txtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Loct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void txtCustName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Cust");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void txtCustName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtCustName.Text == "Press F1 For Help")
                {
                    txtCustName.Text = "";
                    txtCustName.ForeColor = Color.Black;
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

        private void txtCustName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtCustName.Text.Length == 0)
                {
                    txtCustName.Text = "Press F1 For Help";
                    txtCustName.ForeColor = Color.LightGray;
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

        private void txtCustName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Cust");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void txtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Cust");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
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

        private void Btnprocess_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }

        private void Fill()
        {
            try
            {

                dt = BL.SelectNonAccountCreditNote(TxtSCreditNoteNo.Text, "BtnProcess", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtSLocCode.Text, txtCustCode.Text);

                GrdSCreditNoteNo.AutoGenerateColumns = false;
                GrdSCreditNoteNo.DataSource = dt;
                SW.SWRowHeaderNo(GrdSCreditNoteNo);
                    
                        /*GrdSCreditNoteNo.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSCreditNoteNo.Rows.Add();
                            GrdSCreditNoteNo.Rows[i].Cells[0].Value = dt.Rows[i]["CreditNoteNo"].ToString();
                            GrdSCreditNoteNo.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["CreditNoteDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSCreditNoteNo.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                            GrdSCreditNoteNo.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                            GrdSCreditNoteNo.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
                        }*/
                    
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Emp()
        {
            try
            {
                if (txtSLocCode.Text == "Press F1 For Help")
                {
                    txtSLocCode.Text = "";
                }
                if (TxtSCreditNoteNo.Text == "Press F1 For Help")
                {
                    TxtSCreditNoteNo.Text = "";
                }
                if (TxtSLocationCode.Text == "Press F1 For Help")
                {
                    TxtSLocationCode.Text = "";
                }
                if (TxtSCustomerCode.Text == "Press F1 For Help")
                {
                    TxtSCustomerCode.Text = "";
                }
                if (TxtSSalesReturnNo.Text == "Press F1 For Help")
                {
                    TxtSSalesReturnNo.Text = "";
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
        private void Emp1()
        {
            try
            {
                if (txtSLocCode.Text == "")
                {
                    txtSLocCode.ForeColor = Color.Gray;
                    txtSLocCode.Text = "Press F1 For Help";
                    this.txtSLocCode.Leave += new System.EventHandler(this.txtSLocCode_Leave);
                    this.txtSLocCode.Enter += new System.EventHandler(this.txtSLocCode_Enter);

                }
                if (TxtSCreditNoteNo.Text == "")
                {
                    TxtSCreditNoteNo.ForeColor = Color.Gray;
                    TxtSCreditNoteNo.Text = "Press F1 For Help";
                    this.TxtSCreditNoteNo.Leave += new System.EventHandler(this.TxtSCreditNoteNo_Leave);
                    this.TxtSCreditNoteNo.Enter += new System.EventHandler(this.TxtSCreditNoteNo_Enter);

                }
                if (TxtSLocationCode.Text == "")
                {
                    TxtSLocationCode.ForeColor = Color.Gray;
                    TxtSLocationCode.Text = "Press F1 For Help";
                    this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
                    this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);

                }
                if (TxtSCustomerCode.Text == "")
                {
                    TxtSCustomerCode.ForeColor = Color.Gray;
                    TxtSCustomerCode.Text = "Press F1 For Help";
                    this.TxtSCustomerCode.Leave += new System.EventHandler(this.TxtSCustomerCode_Leave);
                    this.TxtSCustomerCode.Enter += new System.EventHandler(this.TxtSCustomerCode_Enter);

                }
                if (TxtSSalesReturnNo.Text == "")
                {
                    TxtSSalesReturnNo.ForeColor = Color.Gray;
                    TxtSSalesReturnNo.Text = "Press F1 For Help";
                    this.TxtSSalesReturnNo.Leave += new System.EventHandler(this.TxtSSalesReturnNo_Leave);
                    this.TxtSSalesReturnNo.Enter += new System.EventHandler(this.TxtSSalesReturnNo_Enter);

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


        private void BtnPending_Click(object sender, EventArgs e)
        {
            try
            {
                GrpCreditNote.Hide();
                GrpPndcreditNote.Show();
                //if (TxtSLocationCode.Text == "Press F1 For Help" && TxtSCustomerCode.Text == "Press F1 For Help" && TxtSSalesReturnNo.Text == "Press F1 For Help")
                //{
                    FillPndCreditNote();
                //}

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FillPndCreditNote()
        {
            try
            {
               DataTable DtDisp = new DataTable();
               DtDisp = BL.SelectNonAccountCreditNote("", "PndCreditNote", SW.AccountYear(), "", "", "", TxtCustomerCode.Text);
                if (DtDisp.Rows.Count > 0)
                {
                   
                    for (int i = 0; i < DtDisp.Rows.Count; i++)
                    {
                        GridpendingCreditNote.Rows.Add();
                        GridpendingCreditNote.Rows[i].Cells[0].Value = DtDisp.Rows[i]["SalesReturnNo"].ToString();
                        if (DtDisp.Rows[i]["SalesReturnDate"].ToString() != null)
                        {
                            GridpendingCreditNote.Rows[i].Cells[1].Value = Convert.ToDateTime(DtDisp.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GridpendingCreditNote.Rows[i].Cells[1].Value = "";
                        }
                        GridpendingCreditNote.Rows[i].Cells[2].Value = DtDisp.Rows[i]["CustomerCode"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[3].Value = DtDisp.Rows[i]["CustomerName"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[4].Value = DtDisp.Rows[i]["TotalAmount"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[5].Value = DtDisp.Rows[i]["LocationCode"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[7].Value = DtDisp.Rows[i]["Invoiceno"].ToString();
                      
                    }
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

        private void BtnClose_Click(object sender, EventArgs e)
        {
            GrpCreditNote.Show();
            GrpPndcreditNote.Hide();
            TxtSLocationCode.Clear();
            TxtSCustomerCode.Clear();
            TxtSSalesReturnNo.Clear();
            TxtsLocationName.Clear();
            
        }

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text == "Press F1 For Help")
            {
                TxtSLocationCode.Text = "";
                TxtSLocationCode.ForeColor = Color.Black;
            }

        }

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text.Length == 0)
            {
                TxtSLocationCode.Text = "Press F1 For Help";
                TxtSLocationCode.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustomerCode_Enter(object sender, EventArgs e)
        {
            if (TxtSCustomerCode.Text.Length == 0)
            {
                TxtSCustomerCode.Text = "Press F1 For Help";
                TxtSCustomerCode.ForeColor = Color.LightGray;
            }

        }

        private void TxtSCustomerCode_Leave(object sender, EventArgs e)
        {
            if (TxtSCustomerCode.Text == "Press F1 For Help")
            {
                TxtSCustomerCode.Text = "";
                TxtSCustomerCode.ForeColor = Color.Black;
            }

        }

        private void TxtSSalesReturnNo_Enter(object sender, EventArgs e)
        {
            if (TxtSSalesReturnNo.Text.Length == 0)
            {
                TxtSSalesReturnNo.Text = "Press F1 For Help";
                TxtSSalesReturnNo.ForeColor = Color.LightGray;
            }

        }

        private void TxtSSalesReturnNo_Leave(object sender, EventArgs e)
        {
            if (TxtSSalesReturnNo.Text == "Press F1 For Help")
            {
                TxtSSalesReturnNo.Text = "";
                TxtSSalesReturnNo.ForeColor = Color.Black;
            }

        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndLocationCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
            FrmV.Show(this);
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSLocationCode.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndLocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSLocationCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndCustomerCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
            FrmV.Show(this);
        }

        private void TxtSCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndCustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSCustomerCode.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndCustomerCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSCustomerCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSSalesReturnNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PndSalesReturn");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
            FrmV.Show(this);
        }

        private void TxtSSalesReturnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PndSalesReturn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSSalesReturnNo.Clear();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtSSalesReturnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PndSalesReturn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NonAccCreditNote");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSSalesReturnNo.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void EnterLeave()
        {
            TxtSLocationCode.ForeColor = Color.Gray;
            TxtSLocationCode.Text = "Press F1 For Help";
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);

            TxtSCustomerCode.ForeColor = Color.Gray;
            TxtSCustomerCode.Text = "Press F1 For Help";
            this.TxtSCustomerCode.Leave += new System.EventHandler(this.TxtSCustomerCode_Leave);
            this.TxtSCustomerCode.Enter += new System.EventHandler(this.TxtSCustomerCode_Enter);

            TxtSSalesReturnNo.ForeColor = Color.Gray;
            TxtSSalesReturnNo.Text = "Press F1 For Help";
            this.TxtSSalesReturnNo.Leave += new System.EventHandler(this.TxtSSalesReturnNo_Leave);
            this.TxtSSalesReturnNo.Enter += new System.EventHandler(this.TxtSSalesReturnNo_Enter);

        }

        private void BtnRefresh1_Click(object sender, EventArgs e)
        {
            try
            {
                EnterLeave();
                TxtSLocationCode.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LoadGrid()
        {
            try
            {
                DataTable DtDisp = new DataTable();
                DtDisp = BL.SelectNonAccountCreditNote("", "PndCreditNote", SW.AccountYear(), "", "", "", "");
                if (DtDisp.Rows.Count > 0)
                {

                    for (int i = 0; i < DtDisp.Rows.Count; i++)
                    {
                        //GridpendingCreditNote.Rows.Add();
                        GridpendingCreditNote.Rows[i].Cells[0].Value = DtDisp.Rows[i]["SalesReturnNo"].ToString();
                        if (DtDisp.Rows[i]["SalesReturnDate"].ToString() != null)
                        {
                            GridpendingCreditNote.Rows[i].Cells[1].Value = Convert.ToDateTime(DtDisp.Rows[i]["SalesReturnDate"]).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            GridpendingCreditNote.Rows[i].Cells[1].Value = "";
                        }
                        GridpendingCreditNote.Rows[i].Cells[2].Value = DtDisp.Rows[i]["CustomerCode"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[3].Value = DtDisp.Rows[i]["CustomerName"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[4].Value = DtDisp.Rows[i]["TotalAmount"].ToString();
                        GridpendingCreditNote.Rows[i].Cells[5].Value = DtDisp.Rows[i]["LocationCode"].ToString();
                        //GridpendingCreditNote.Rows[i].Cells[6].Value = DtDisp.Rows[i]["Select"].ToString();
                        //GrpPndcreditNote.Rows[i].Cells[9].Value = Convert.ToDouble(DtDisp.Rows[i]["debitAmount"]).ToString("F2");
                    }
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

        private void BtnPndProcess_Click(object sender, EventArgs e)
        {
            //Emp();
            //LoadGrid();
            //Emp1();
            try
            {
                for(int i=0;i <= GridpendingCreditNote.Rows.Count - 1;i++)
                {
                if (Convert.ToBoolean(GridpendingCreditNote.Rows[i].Cells[6].Value) == true)
                {
                    if (TxtCustomerCode.Text == GridpendingCreditNote.Rows[i].Cells[2].Value.ToString())
                    {
                        dt = BL.SelectNonAccountCreditNote("", "PndCreditNoteFill", "", "", "", "", TxtCustomerCode.Text);

                        for (int j = 0; j <= dt.Rows.Count - 1; j++)
                        {
                            GrdCreditNote.Rows.Add();
                            GrdCreditNote.Rows[GrdCreditNote.Rows.Count-2].Cells[0].Value = "New Ref.";
                            GrdCreditNote.Rows[GrdCreditNote.Rows.Count-2].Cells[1].Value = dt.Rows[j]["SalesReturnNo"].ToString();
                            GrdCreditNote.Rows[GrdCreditNote.Rows.Count-2].Cells[2].Value = Convert.ToDateTime(dt.Rows[j]["SalesReturnDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdCreditNote.Rows[GrdCreditNote.Rows.Count-2].Cells[3].Value = dt.Rows[j]["TotalAmount"].ToString();
                            // GrdCreditNote.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                            GrdCreditNote.Rows[GrdCreditNote.Rows.Count-2].Cells[8].Value = "Debit";
                            //GrdCreditNote.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                           
                        }
                        dt.Rows.Clear();
                    }
                
                }
            }

                MessageBox.Show("Process Completed", SW.strCompanyName);
                
            }
                
             catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
           // }
        
             
        }

        private void BtnPndShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocationCode.Clear();
                TxtSCustomerCode.Clear();
                TxtSSalesReturnNo.Clear();
                TxtsLocationName.Clear();
                EnterLeave();
                FillPndCreditNote();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnnCancel_Click(object sender, EventArgs e)
        {
            GrpCreditNote.Show();
            GrpPndcreditNote.Hide();
            TxtSLocationCode.Clear();
            TxtSCustomerCode.Clear();
            TxtSSalesReturnNo.Clear();
            TxtsLocationName.Clear();
            ClearControl();
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            
            dtCreditDet.Rows.Clear();
            DataRow DRow;
            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text;
            string strpartyCode = "";
            string strPartyCode1 = "";
            bool PartyExist = false;
            for (int i = 0; i <= GridpendingCreditNote.Rows.Count - 1; i++)
            {

                if (GridpendingCreditNote.Rows[i].Cells[6].Value != null)
                {
                    if (Convert.ToDouble(GridpendingCreditNote.Rows[i].Cells[6].Value) > 0)
                    {
                        if ((strpartyCode == "") && (strPartyCode1 == ""))
                        {
                            strpartyCode = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[2].Value);
                            strPartyCode1 = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[2].Value);
                        }
                        else
                        {
                            strPartyCode1 = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[2].Value);
                        }
                        if (strpartyCode != strPartyCode1)
                        {
                            PartyExist = true;

                            break;
                        }

                    }
                }
            }

            if (PartyExist == false)
            { 
                int RowNo = 0;
                GrdCreditNote.Rows.Clear();
                double dblCreditAmount = 0;
                for (int i = 0; i <= GridpendingCreditNote.Rows.Count - 1; i++)
                {

                    if (GridpendingCreditNote.Rows[i].Cells[6].Value != null)
                    {
                        if (Convert.ToDouble(GridpendingCreditNote.Rows[i].Cells[6].Value) > 0)
                        {
                            DRow = dtCreditDet.NewRow();

                            dtCreditDet.Columns.Add(new DataColumn("CreditNoteNo", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("SalesReturnNo", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("SalesReturnDate", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("CustomerCode", typeof(string)));

                            dtCreditDet.Columns.Add(new DataColumn("CustomerName", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("LocationCode", typeof(string)));

                            dtCreditDet.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                            dtCreditDet.Columns.Add(new DataColumn("Select", typeof(string)));

                            dtCreditDet.Columns.Add(new DataColumn("SlNo", typeof(int)));


                            DRow["CreditNoteNo"] = Convert.ToString(com);
                            DRow["SalesReturnNo"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[0].Value);
                            DRow["SalesReturnDate"] = Convert.ToDateTime(GridpendingCreditNote.Rows[i].Cells[1].Value).ToString("MM/dd/yyyy");
                            DRow["CustomerCode"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[2].Value);
                            DRow["CustomerName"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[3].Value);
                            DRow["TotalAmount"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[4].Value);
                            DRow["LocationCode"] = Convert.ToInt16(GridpendingCreditNote.Rows[i].Cells[5].Value);
                            DRow["InvoiceNo"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[7].Value);
                            DRow["Select"] = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[6].Value);
                            DRow["SlNo"] = Convert.ToInt32(i + 1);

                            dtCreditDet.Rows.Add(DRow);


                            GrdCreditNote.Rows.Add();
                            GrdCreditNote.Rows[RowNo].Cells[0].Value = "New Ref.";
                            GrdCreditNote.Rows[RowNo].Cells[1].Value = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[7].Value);
                            GrdCreditNote.Rows[RowNo].Cells[2].Value = Convert.ToDateTime(GridpendingCreditNote.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                            GrdCreditNote.Rows[RowNo].Cells[3].Value = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[4].Value);
                            GrdCreditNote.Rows[RowNo].Cells[4].Value = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[4].Value);
                            GrdCreditNote.Rows[RowNo].Cells[6].Value = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[4].Value);
                            dblCreditAmount = dblCreditAmount + Convert.ToDouble(GridpendingCreditNote.Rows[i].Cells[4].Value);
                            GrdCreditNote.Rows[RowNo].Cells[8].Value = "Credit";
                            GrdCreditNote.Rows[RowNo].Cells[9].Value = Convert.ToString(GridpendingCreditNote.Rows[i].Cells[0].Value);
                            RowNo = RowNo + 1;
                        }
                    }
                }
            }
            
            GrpCreditNote.Show();
            GrpPndcreditNote.Hide();
            TxtSLocationCode.Clear();
            TxtSCustomerCode.Clear();
            TxtSSalesReturnNo.Clear();
            TxtsLocationName.Clear();
        }

        private void GrdAccount_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (e.RowIndex != -1)
                {
           
                    if (e.ColumnIndex == 3 && Convert.ToDouble(GrdAccount.Rows[e.RowIndex].Cells[3].Value) > 0)
                    {
                        DataTable dts = new DataTable();
                        dts = BL.SelectPurDetails(GrdAccount.CurrentRow.Cells[1].Value.ToString(), "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        if (dts.Rows.Count > 0)
                        {
                            PnlCostCenter.Visible = true;
                            PnlCostCenter.BringToFront();
                            PnlCostCenter.Height = 391;
                            txtAccCode.Text = GrdAccount.CurrentRow.Cells[1].Value.ToString();
                            GrdCostCenter.Rows.Clear();
                            txtCostAmount.Text = GrdAccount.CurrentRow.Cells[3].Value.ToString();
                            GrdCostCenter.Rows.Clear();
                            int intCount = DtCost.Rows.Count;
                            int intRow = 0;
                            if (DtCost.Rows.Count > 0)
                            {
                                for (int i = 0; i <= intCount - 1; i++)
                                {
                                    if (DtCost.Rows[i][1].ToString() == GrdAccount.CurrentRow.Cells[1].Value.ToString())
                                    {
                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[intRow].Cells[0].Value = DtCost.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[1].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DtCost.Rows[i]["LocationCode"].ToString());
                                        GrdCostCenter.Rows[intRow].Cells[2].Value = DtCost.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[3].Value = DtCost.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[intRow].Cells[4].Value = DtCost.Rows[i]["Amount"].ToString();

                                        intRow++;
                                    }
                                }
                            }
                            

                            if (intRow==0)
                            {
                                dt = BL.SelectPurDetails("", "AllCostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text, "", "", "", "");
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {

                                        GrdCostCenter.Rows.Add();
                                        GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                                        GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
                                    }
                                }

                            }
                        }
                    }



                }
                int count = 0;
                count = GrdAccount.Rows.Count;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void btnCostSave_Click(object sender, EventArgs e)
        {

            try
            {
                int intCount = DtCost.Rows.Count;
                intCount = GrdCostCenter.Rows.Count;

                double Amount = 0;


                for (int i = 0; i < intCount - 1; i++)
                {
                    if (GrdCostCenter.Rows[i].Cells[4].Value != null)
                    {
                        Amount = Amount + Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                    }
                }

                if (Convert.ToDouble(txtCostAmount.Text) - Convert.ToDouble(Amount) == 0.0)
                {
                    intCount = DtCost.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (DtCost.Rows[intCount - 1][1].ToString() == txtAccCode.Text)
                            {
                                DtCost.Rows.Remove(DtCost.Rows[intCount - 1]);
                            }

                            intCount -= 1;
                        }
                    }
                    intCount = GrdCostCenter.Rows.Count;
                    DataRow drRow;
                    for (int i = 0; i < intCount - 1; i++)
                    {
                        if (GrdCostCenter.Rows[i].Cells[0].Value.ToString() != "")
                        {
                            drRow = DtCost.NewRow();
                            drRow["CreditNoteNo"] = TxtLocationCode.Text + txtCodeGen.Text + TxtCreditNoteNo.Text;
                            drRow["AccCode"] = txtAccCode.Text;
                            drRow["LocationCode"] = GrdCostCenter.Rows[i].Cells[0].Value.ToString();
                            drRow["CostCenterCode"] = GrdCostCenter.Rows[i].Cells[2].Value.ToString();
                            drRow["CostCenterName"] = GrdCostCenter.Rows[i].Cells[3].Value.ToString();
                            drRow["Amount"] = GrdCostCenter.Rows[i].Cells[4].Value.ToString();
                            drRow["RowNo"] = GrdAccount.CurrentRow.Index.ToString();
                            drRow["SlNo"] = i + 1;

                            DtCost.Rows.Add(drRow);

                        }
                    }
                    PnlCostCenter.Height = 301;
                    PnlCostCenter.Visible = false;

                }
                else
                {
                    MessageBox.Show("Cost Center Amount Mismatch");
                    return;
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

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            PnlCostCenter.Height = 301;
            PnlCostCenter.Visible = false;

        }

        private void GrdCostCenter_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Double _GridAmount, _TotalAmt;
                _TotalAmt = 0;
                for (int i = 0; i < GrdCostCenter.RowCount - 1; i++)
                {
                    _GridAmount = Convert.ToDouble(GrdCostCenter.Rows[i].Cells[4].Value);
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotCostCenter.Text = (_TotalAmt.ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCenter_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCenter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void AccountTotalCal()
        {
            Double TotalDebit = 0.00, TotalCredit = 0.00,Amount=0.0;
            
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                TotalDebit = TotalDebit + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                TotalCredit = TotalCredit + Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);

                if (Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) == "BY")
                {
                    string FallsUnder = SW.SWGet_Name("FallsUnder", "Tbl_Account", "AccCode", Convert.ToString(GrdAccount.Rows[i].Cells[1].Value));

                  //  if (FallsUnder == "Direct Expenses" || FallsUnder == "Direct Incomes" || FallsUnder == "Indirect Expenses" || FallsUnder == "Indirect Incomes")
                    if (FallsUnder == "Direct Expenses" || FallsUnder == "Indirect Expenses" )
                    {
                        Amount = Amount + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                    }

                }
            
            }
            TxtTotalDebit.Text = TotalDebit.ToString();
            TxtTotalCredit.Text = TotalCredit.ToString();
            txtReimbursement.Text = Amount.ToString();
        }

        private void ClearControl()
        {
            TxtAmountInWords.Clear();
            txtGoodsValue.Clear();
            txtOtherValue.Clear();
            TxtTotalCredit.Clear();
            TxtTotalDebit.Clear();
            TxtTotalAmount.Clear();
            txtReimbursement.Clear();
            txtOthers.Clear();
            txttransporter.Clear();
            txtMaterial.Clear();
            txtServiceValue.Clear();
            txtTds30kvalue.Clear();
            txtTdsAdvance.Clear();
        }


        private bool InnerGridChk()
        {
            bool ChkQty = true;

            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                string AccCode = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                double Amount = Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);

                int intCount = DtCost.Rows.Count;
                double totalamount = 0;

                DataTable dts = new DataTable();
                dts = BL.SelectPurDetails(AccCode, "CostCenterApplicable", MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                if (dts.Rows.Count > 0)
                {
                    while (intCount > 0)
                    {
                        if (DtCost.Rows[intCount - 1][1].ToString() == AccCode)
                        {
                            totalamount = totalamount + Convert.ToDouble(DtCost.Rows[intCount - 1]["Amount"]);
                        }

                        intCount -= 1;
                    }
                    if (Math.Round(Amount, 2) != Math.Round(totalamount, 2))
                    {
                        ChkQty = false;
                        MessageBox.Show("Cost Center Amount Not Matched", SW.strCompanyName);
                        goto EndSt;
                    }
                    else
                    {
                        ChkQty = true;
                    }
                }

            }
        EndSt:
            return ChkQty;
        }


       
        private void TxtCreditNoteDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtCreditNoteDate);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdCreditNote_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdCreditNote.Rows[e.RowIndex].Cells[6].Value = GrdCreditNote.Rows[e.RowIndex].Cells[4].Value;

            }

            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdCreditNote.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 1)
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[7].Value = (Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdCreditNote.Rows[e.RowIndex].Cells[6].Value));
                }

                SubTotal();

            }
        }

        private void GrdCreditNote_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                GrdCreditNote.Rows[e.RowIndex].Cells[6].Value = GrdCreditNote.Rows[e.RowIndex].Cells[4].Value;
                SubTotal();
            }
        }

        private void GrdCreditNote_CellMouseUp(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdCreditNote.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 0)
                {
                    GrdCreditNote.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    GrdCreditNote.Rows[e.RowIndex].Cells[7].Value = "0.00";
                }
                else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value) == 0)
                    {
                        GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value = GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].Value;
                    }
                }


                if (string.IsNullOrEmpty(Convert.ToString(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[6].Value = GrdCreditNote.Rows[GrdCreditNote.CurrentRow.Index].Cells[4].Value;
                }


                SubTotal();

            }

        }

        private void GrdCreditNote_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            //int SelectVal = 0;
            //SelectVal = Convert.ToInt32(GrdCreditNote.Rows[e.RowIndex].Cells[5].Value);
            //if (SelectVal == 0)
            //{
            //    GrdCreditNote.Rows[e.RowIndex].Cells[10].Value = "0.00";
            //    GrdCreditNote.Rows[e.RowIndex].Cells[11].Value = "0.00";
            //}
            
             

        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Non Accounts Credit Note");
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            string Credit = VoucherNo;
            TxtCreditNoteNo.Text = Credit.ToString().Substring(6);
            TxtCreditNoteDate.Text = Convert.ToDateTime(SW.SWGet_Name("CreditNoteDate", "Tbl_CreditNoteHt", "CreditNoteNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayDtTable(VoucherNo, "SelectDt");
            DisplayAccountDtTable(VoucherNo, "SelectAccountDt");
            DisplayCostCenter(VoucherNo, "SelectCostDt");
            AccountTotalCal();
            SW.SWFormButtonStatus(this, "Update");
        }

        private void TxtRemarks_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void TxtRemarks_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        }

        private void TxtRemarks_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "CreditNoteLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtRemarks.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdAccount.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdAccount.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GrdAccount.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "CreditNoteLastLedger", Acccode);
                        if (Dt.Rows.Count > 0)
                        {
                            TxtRemarks.Text = Dt.Rows[0]["Narration"].ToString();
                        }
                        else
                        {
                            TxtRemarks.Text = "";
                        }
                    }
                    else
                    {
                        TxtRemarks.Text = "";
                    }
                }
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlCreditNote, e);
            base.OnKeyDown(e);

        }

        private void TxtCreditNoteDate_Leave(object sender, EventArgs e)
        {
            CheckDate(TxtCreditNoteDate.Text);
        }

        private void GrdCreditNote_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            //if (e.ColumnIndex == 8)
            //{
            //    Caltotal();
            //}
            //if (e.ColumnIndex == 9)
            //{
            //    Caltotal();
            //}
        }

        private void CmbAgnstRef_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text != "")
            //{
                CodeGen();
                if (CmbAgnstRef.Text == "Line Rejection")
                {
                    TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "CN";
                }
                else if (CmbAgnstRef.Text == "Against Debit")
                {
                    TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "PC";
                }
                else if (CmbAgnstRef.Text == "Sale Return")
                {
                    TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "SR";
                }
                else if (CmbAgnstRef.Text == "Price Decrease")
                {
                    TxtCreditNoteNo.Text = Convert.ToString(string.Format("{0:D5}", IntIncNo)) + "PD";
                }
            //}
            //else
            //{
            //    MessageBox.Show("Please Select the Location Code", SW.strCompanyName);
            //    return;
            //    CmbAgnstRef.SelectedIndex = -1;
            //    TxtLocationCode.Focus();
            //}
        }

        private void CmbAgnstRef_Leave(object sender, EventArgs e)
        {
            CodeGen();
        }

        private void CmbAgnstRef_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbAgnstRef_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
