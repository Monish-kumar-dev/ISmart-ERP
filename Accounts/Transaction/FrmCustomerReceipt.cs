using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;

namespace SWOT_MFG
{
    public partial class FrmCustomerReceipt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
        DataRow DRow1;
        string FlagG = "CS", CurrencyFlag = "";

        Double TotReceivedAmountInv = 0.00, TotBankCharges = 0.00, TotTDS = 0.00;
        String CrEntryCode = "", BankCurrencyCode = "";

        public FrmCustomerReceipt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void CodeGen()
        {
            try
            {
                FlagG = "CS";
                txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("Tbl_CustomerReceiptHd", "IncNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                TxtReceiptNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                TxtReceiptDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountYear.Text = MdlAuto.StrAccYear;
                TxtTotalAmount.Text = "0.00";
                TxtTotalAmount1.Text = "0.00";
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
                FlagG = "CS";
                txtCodeGen.Text = Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("Tbl_CustomerReceiptHd", "IncNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMM"));
                TxtReceiptNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                //TxtReceiptDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountYear.Text = MdlAuto.StrAccYear;
                TxtTotalAmount.Text = "0.00";
                TxtTotalAmount1.Text = "0.00";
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
                    FlagG = "CS";
                    txtCodeGen.Text = Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMMdd");
                    IntIncNo = SW.SWGetMaxCode1("Tbl_CustomerReceiptHd", "IncNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMM"));
                    TxtReceiptNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                }
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtCodeGen.Text + TxtReceiptNo.Text;// +'/' + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ReceiptNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("AmountReceived", typeof(string)));
                DtData.Columns.Add(new DataColumn("BankCharges", typeof(string)));
                DtData.Columns.Add(new DataColumn("TDS", typeof(string)));
                DtData.Columns.Add(new DataColumn("ForexChanges", typeof(string)));
                DtData.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChkSelect", typeof(string)));
                DtData.Columns.Add(new DataColumn("Division", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdCustomerReceipt.RowCount - 1; i++)
                {
                    if (Convert.ToBoolean(GrdCustomerReceipt.Rows[i].Cells[9].Value) == true)
                    {
                        DRow = DtData.NewRow();
                        DRow["ReceiptNo"] = Convert.ToString(com);
                        if (Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value) != "Openbalance")
                        {
                            DRow["InvoiceNo"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value).Remove(7, 1);
                        }
                        else
                        {
                            DRow["InvoiceNo"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value);
                        }
                        DRow["InvoiceDate"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[1].Value);
                        DRow["InvoiceAmount"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[2].Value);
                        DRow["BalanceAmount"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[3].Value);
                        DRow["AmountReceived"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[4].Value);
                        DRow["BankCharges"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[5].Value);
                        DRow["TDS"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[6].Value);
                        DRow["ForexChanges"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[7].Value);
                        DRow["Balance"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[8].Value);
                        if (Convert.ToBoolean(GrdCustomerReceipt.Rows[i].Cells[9].Value) == true)
                        {
                            DRow["ChkSelect"] = "1";
                        }
                        else
                        {
                            DRow["ChkSelect"] = "0";
                        }

                        DRow["Division"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[11].Value);
                        DRow["Remarks"] = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[12].Value);
                        DRow["SlNo"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                DtAllocate1 = DtData1;
                String CurrencyValue = "", TotalINRValue = "", WithoutProject = "", Cancel = "";
                if (TxtCurrencyValue.Text == "")
                {
                    CurrencyValue = "0.00";
                }
                else
                {
                    CurrencyValue = TxtCurrencyValue.Text;
                }
                if (TxtTotatlNRValue.Text == "")
                {
                    TotalINRValue = "0.00";
                }
                else
                {
                    TotalINRValue = TxtTotatlNRValue.Text;
                }
                if (ChkWithoutProject.Checked == true)
                {
                    WithoutProject = "1";
                }
                else
                {
                    WithoutProject = "0";
                }
                if (TxtCurrencyCode.Text != BankCurrencyCode)
                {
                    CurrencyFlag = "1";
                }
                else
                {
                    CurrencyFlag = "0";
                }
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }
                dt = BL.CustomerReceipt(com.ToString(), TxtReceiptDate.Text, TxtAccountYear.Text, TxtCustomerCode.Text, TxtCustomerName.Text, TxtCustomerRefNo.Text, CmbReceiptType.Text,
                TxtTotalAmount.Text, TxtAmountInWords.Text, TxtAccountCode.Text, TxtAccountName.Text, TxtDDChequeNo.Text, TxtBankCode.Text, TxtBankName.Text, TxtTotalAmount1.Text, TxtAgainstInvNo.Text,
                TxtNaration.Text, TxtReceiptNo.Text.ToString().Substring(0, 5), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                DtAllocate1, txtCodeGen.Text, FlagG, TxtNEFTNo.Text, TxtProjectCode.Text, TxtCurrencyCode.Text, CurrencyValue, TotalINRValue, WithoutProject, CurrencyFlag, Cancel, TxtCancelReason.Text);
                String DDNo = "";
                if (CmbReceiptType.Text == "NEFT")
                {
                    DDNo = TxtNEFTNo.Text;
                }
                else
                {
                    DDNo = TxtDDChequeNo.Text;
                }
                if (ChkCancel.Checked == false)
                {
                    if (CmbReceiptType.Text != "Advance Adjustment")
                    {
                        string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtBankCode.Text);

                        if (bCurrencyCode != "INR")
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, TxtAccountCode.Text, TxtCustomerCode.Text, (Convert.ToDouble(TotReceivedAmountInv) * Convert.ToDouble(TxtCurrencyValue.Text)).ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, TotReceivedAmountInv.ToString());

                            if (TotBankCharges > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, CrEntryCode, TxtCustomerCode.Text, (Convert.ToDouble(TotBankCharges) * Convert.ToDouble(TxtCurrencyValue.Text)).ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, TotBankCharges.ToString());
                            }
                            if (TotTDS > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, "A00260", TxtCustomerCode.Text, (Convert.ToDouble(TotTDS) * Convert.ToDouble(TxtCurrencyValue.Text)).ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, TotTDS.ToString());
                            }
                        }
                        else
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, TxtAccountCode.Text, TxtCustomerCode.Text, TotReceivedAmountInv.ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, "0");

                            if (TotBankCharges > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, CrEntryCode, TxtCustomerCode.Text, TotBankCharges.ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, "0");
                            }
                            if (TotTDS > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, "A00260", TxtCustomerCode.Text, TotTDS.ToString(), TxtAccountCode.Text, DDNo, TxtNaration.Text, "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, "0");
                            }
                        }

                        for (int i = 0; i < GrdCustomerReceipt.RowCount - 1; i++)
                        {
                            if (Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[7].Value) > 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, TxtCustomerCode.Text, "A00154", Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[7].Value), TxtAccountCode.Text, DDNo, "Invoice No Against " + Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value), "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, "0");
                            }
                            else if (Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[7].Value) < 0)
                            {
                                dt = BL.GACTransaction(com.ToString(), TxtReceiptDate.Text, "A00136", TxtCustomerCode.Text, Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[7].Value).Remove(0, 1), TxtAccountCode.Text, DDNo, "Invoice No Against " + Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value), "GCS", "", TxtAccountYear.Text, "", TxtReceiptDate.Text, "0", "", "", "0", FlagType, "0");
                            }
                        }
                    }
                }
                else
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GCS", "Delete");
                }


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    if (StrAction == "Save")
                    {
                        ShowRpt();
                    }
                    if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        SW.PrintRpt("CustReceipt.rpt", "Tbl_CustomerReceiptHd", "ReceiptNo", txtCodeGen.Text + TxtReceiptNo.Text);
                    }
                    GrdCustomerReceipt.Rows.Clear();
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP2.Enabled = true;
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

        ReportDocument cryRpt;
        private void ShowRpt()
        {
            SW.Readinifile();
            String PathLocation = String.Format("{0}\\CustomerReceipts\\", Path.GetDirectoryName(Application.ExecutablePath));
            String reportPath = String.Format("{0}\\Reports\\CustReceipt.rpt", Path.GetDirectoryName(Application.ExecutablePath));
            cryRpt = new ReportDocument();
            cryRpt.Load(reportPath);
            cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
            ExportOptions CrExportOptions;
            DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
            PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
            CrDiskFileDestinationOptions.DiskFileName = PathLocation + txtCodeGen.Text + TxtReceiptNo.Text + ".pdf";
            CrExportOptions = cryRpt.ExportOptions;
            {
                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                CrExportOptions.FormatOptions = CrFormatTypeOptions;
            }
            String strFormula = ("({Tbl_CustomerReceiptHd.ReceiptNo} = '") + txtCodeGen.Text + TxtReceiptNo.Text + "')";

            ConnectionInfo connectionInfo = new ConnectionInfo();
            connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
            connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
            connectionInfo.UserID = SW.ini_USERID.Trim();
            connectionInfo.Password = SW.ini_PASSWORD.Trim();
            SetDBLogonForReport(connectionInfo, cryRpt);
            cryRpt.RecordSelectionFormula = strFormula;
            cryRpt.Export();
            cryRpt.Close();

            SqlConnection con = SW.SwotConnection();
            SqlCommand cmd;
            con = SW.SwotConnection();
            con.Open();
            string qry3 = "USPI_CustomerReceiptMail '" + txtCodeGen.Text + TxtReceiptNo.Text + "','" + PathLocation + "'";
            cmd = new SqlCommand(qry3, con);
            SqlDataReader dr = cmd.ExecuteReader();
            con.Close();
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            try
            {
                Tables tables = reportDocument.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GCS";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtReceiptNo.Text, Flg, "Delete");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                SubTotal();
                if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "NEFT" || CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    if (TxtTotalAmount.Text=="") TxtTotalAmount.Text="0.00";
                    if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
                    if (BankCurrencyCode == TxtCurrencyCode.Text)
                    {
                        if (Convert.ToDouble(TxtTotalAmount.Text) != Convert.ToDouble(TxtTotalAmount1.Text))
                        {
                            MessageBox.Show("Total Amount Missmatch", CompanyName);
                            return;
                        }
                    }
                    else
                    {
                        Double a = Math.Round((Convert.ToDouble(TxtTotalAmount1.Text) * Convert.ToDouble(TxtCurrencyValue.Text)), 3);
                        Double b = Math.Round(a, 2, MidpointRounding.AwayFromZero);
                        if (Convert.ToDouble(TxtTotalAmount.Text) != b)
                        {
                            MessageBox.Show("Total Amount Missmatch", CompanyName);
                            return;
                        }
                    }
                }
                if (SW.ValidateForm(this))
                {
                    AddInvoiceNo();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdCustomerReceipt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DTP2.Enabled = true;
                    CodeGen();
                    ChkWithoutProject.Enabled = true;
                    CmbReceiptType.Focus();                   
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
                    case "Cust":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        break;
                    case "CustGroup":
                        GrdCustomerReceipt.Rows.Clear();
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        TxtProjectCode.Clear();
                        TxtProjectName.Clear();
                        TxtCurrencyCode.Clear();
                        TxtCurrencyType.Clear();
                        break;
                    case "Receipt":
                        TxtSReceiptNo.Text = FrmView.listvar;
                        break;
                    case "ACCode":
                        if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                        {
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;

                        }
                        else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "NEFT" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance Adjustment")
                        {
                            TxtAccountCode.Text = FrmView.listvar;
                            TxtAccountName.Text = FrmView.ListSubVar;

                            TxtBankCode.Text = FrmView.listvar;
                            TxtBankName.Text = FrmView.ListSubVar;
                        }
                        break;
                    case "ProjectMaster":
                        TxtProjectName.Text = FrmView.ListSubVar;
                        TxtCurrencyCode.Text = FrmView.ListSubVar1;
                        TxtCurrencyType.Text = FrmView.ListSubVar2;
                        TxtProjectCode.Text = FrmView.listvar;
                        TxtCurrencyValue.Focus();
                        break;
                    case "CurrencyMaster":
                        TxtCurrencyCode.Text = FrmView.listvar;
                        TxtCurrencyType.Text = FrmView.ListSubVar;
                        TxtCurrencyValue.Focus();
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

        private void FrmCustomerReceipt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSCustomerReceipt);
                SW.SWGridColor(GrdCustomerReceipt);
                SW.SWGridColor(GrdCustRecptInn);
                SW.SWRowHeaderNo(GrdSCustomerReceipt);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP2.Enabled = true;
                CodeGen();
                FillGrid();
                CmbReceiptType.Focus();

                DtData1.Columns.Add(new DataColumn("ReceiptNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReptNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReptDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BankName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("CheckDD", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ChkSelect", typeof(string)));
                DtData1.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustomerReceipt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmCustomerReceipt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    if (ChkFlag == true)
                    {
                        SW.SWFormKeyPress(this, e.KeyChar);
                    }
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

        private void CmbReceiptType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {                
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Cust":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Cust", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Receipt":
                        SW.SWComSearch("select distinct ReceiptNo,ReceiptDate,CustomerCode,CustomerName,TotalAmount from Tbl_CustomerReceiptHd where Accyear='" + MdlAuto.StrAccYear + "'", "Receipt", "ReceiptNo", "ReceiptDate", this, "where", "Receipt No", "Receipt Date", "Desc", "CustomerCode", "Customer Code", "Customername", "Customer Name", "TotalAmount", "Total Amount", "", "", "", "", "", 0, "");
                        break;
                    case "CustGroup":
                        SW.SWComSearch("select distinct CUSTCODE,CUSTNAME from TBLGCUST", "CustGroup", "CUSTCODE", "CUSTNAME", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ACCode":
                        if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                        {
                            SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Cash A/C'", "ACCode", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "NEFT" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance Adjustment")
                        {
                            SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Bank A/C'", "ACCode", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ProjectMaster":
                        SW.SWComSearch("Select Distinct B.ProjectCode,C.ProjectName,C.CurrencyCode,D.CurrencyName From ViwInvoiceReceipBal A,Tbl_InvoiceHt B,Tbl_ProjectMaster C,Tbl_CurrencyMaster D Where A.InvoiceNo=B.InvoiceNo And B.ProjectCode=C.ProjectCode And C.CurrencyCode=D.CurrencyCode And A.Balance>0 And A.CustomerCode='" + TxtCustomerCode.Text + "'", "ProjectMaster", "B.ProjectCode", "C.ProjectName", this, "Where", "Project Code", "Project Name", "Asc", "C.CurrencyCode", "Currency Code", "D.CurrencyName", "Currency Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "CurrencyMaster":
                        SW.SWComSearch("Select Distinct CurrencyCode,CurrencyName From Tbl_CurrencyMaster", "CurrencyMaster", "CurrencyCode", "CurrencyName", this, "Where", "Currency Code", "Currency Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData1);
                for (int i = 0; i < GrdCustRecptInn.RowCount - 1; i++)
                {
                    string com = TxtReceiptNo.Text + "/" + TxtAccountYear.Text;
                    DRow1 = DtData1.NewRow();

                    DRow1["ReceiptNo"] = Convert.ToString(TxtReceiptNo.Text + "/" + TxtAccountYear.Text);
                    DRow1["InvoiceNo"] = Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value);
                    DRow1["ReptNo"] = Convert.ToString(GrdCustRecptInn.Rows[i].Cells[0].Value);

                    if (Convert.ToString(GrdCustRecptInn.Rows[i].Cells[1].Value) != "")
                    {
                        // DRow1["ReptDate"] = Convert.ToDateTime(GrdCustRecptInn.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                        DRow1["ReptDate"] = (Convert.ToString(GrdCustRecptInn.Rows[i].Cells[1].Value).ToString()).Substring(0, 10);
                    }
                    else
                    {
                        DRow1["ReptDate"] = Convert.ToString(GrdCustRecptInn.Rows[i].Cells[1].Value);
                    }

                    DRow1["BankName"] = Convert.ToString(GrdCustRecptInn.Rows[i].Cells[2].Value);
                    DRow1["CheckDD"] = Convert.ToString(GrdCustRecptInn.Rows[i].Cells[3].Value);
                    DRow1["Amount"] = Convert.ToDouble(GrdCustRecptInn.Rows[i].Cells[4].Value);
                    if (Convert.ToBoolean(GrdCustRecptInn.Rows[i].Cells[5].Value) == true)
                    {
                        DRow1["ChkSelect"] = "1";
                    }
                    else
                    {
                        DRow1["ChkSelect"] = "0";
                    }
                    DRow1["BillAmount"] = Convert.ToDouble(GrdCustRecptInn.Rows[i].Cells[6].Value);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    DRow1["RowNo"] = Convert.ToInt32(GrdCustRecptInn.CurrentCell.RowIndex + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string ReceiptNo = Convert.ToString(TxtReceiptNo.Text + "/" + TxtAccountYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string InvoiceNo = Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value);
                        if ((DtData1.Rows[j - 1]["ReceiptNo"].ToString() == ReceiptNo && DtData1.Rows[j - 1]["InvoiceNo"].ToString() == InvoiceNo))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void InnerDataDelF2(DataTable DT1, String InvoiceNo)
        {
            try
            {
                string VntWoNo = Convert.ToString(TxtReceiptNo.Text + "/" + TxtAccountYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntWoNo & (DtData1.Rows[j - 1][1].ToString() == InvoiceNo)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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
                Double _InvoiceAmt, _InvoiceBal, _AmtReceived, _Balance, TotalReceivedAmount = 0.00, BankCharges = 0.00,
                    ForexChanges, TDS = 0.00;
                _InvoiceAmt = 0; _AmtReceived = 0; _Balance = 0;
                TotReceivedAmountInv = 0.00;
                TotBankCharges = 0.00;
                TotTDS = 0.00;
                if (BankCurrencyCode == TxtCurrencyCode.Text)
                {
                    for (int i = 0; i < GrdCustomerReceipt.RowCount - 1; i++)
                    {
                        _InvoiceAmt = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[2].Value);
                        _InvoiceBal = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[3].Value);
                        //GrdCustomerReceipt.Rows[i].Cells[3].Value = Convert.ToDouble(_InvoiceAmt);
                        _AmtReceived = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[4].Value);
                        ForexChanges = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[7].Value);
                        BankCharges = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[5].Value);
                        TDS = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[6].Value);
                        if (Math.Round((_AmtReceived + BankCharges + TDS), 2) > _InvoiceBal)
                        {
                            MessageBox.Show("Received Amount should not be greater then Balance Amount:" + _InvoiceBal, CompanyName);
                            GrdCustomerReceipt.Rows[i].Cells[4].Value = 0.00;
                            _AmtReceived = 0.00;
                        }
                        TxtTotalAmount1.Text = Math.Round(TotalReceivedAmount, 2).ToString();
                        TotReceivedAmountInv = TotReceivedAmountInv + _AmtReceived;
                        TotBankCharges = TotBankCharges + BankCharges;
                        TotTDS = TotTDS + TDS;
                        _Balance = Convert.ToDouble(Math.Round(_InvoiceBal, 2) - (Math.Round(_AmtReceived, 2) + Math.Round(BankCharges, 2) + Math.Round(TDS, 2)));
                        GrdCustomerReceipt.Rows[i].Cells[8].Value = Convert.ToDouble(_Balance);
                        TotalReceivedAmount = TotalReceivedAmount + (_AmtReceived + BankCharges + TDS);
                    }
                    TxtTotalAmount1.Text = Math.Round(TotalReceivedAmount, 2).ToString();
                }
                else
                {
                    for (int i = 0; i < GrdCustomerReceipt.RowCount - 1; i++)
                    {
                        _InvoiceAmt = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[2].Value);
                        _InvoiceBal = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[3].Value);
                        //GrdCustomerReceipt.Rows[i].Cells[3].Value = Convert.ToDouble(_InvoiceAmt);
                        _AmtReceived = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[4].Value) / Convert.ToDouble(TxtCurrencyValue.Text);
                        BankCharges = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[5].Value) / Convert.ToDouble(TxtCurrencyValue.Text);
                        TDS = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[6].Value) / Convert.ToDouble(TxtCurrencyValue.Text);
                        ForexChanges = Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[7].Value) / Convert.ToDouble(TxtCurrencyValue.Text);
                        if ((Math.Round(_AmtReceived, 2) + Math.Round(BankCharges, 2) + Math.Round(TDS, 2)) > _InvoiceBal)
                        {
                            MessageBox.Show("Received Amount should not be greater then Balance Amount:" + _InvoiceBal, CompanyName);
                            GrdCustomerReceipt.Rows[i].Cells[4].Value = 0.00;
                            _AmtReceived = 0.00;
                        }
                        TotReceivedAmountInv = TotReceivedAmountInv + Math.Round((_AmtReceived * Convert.ToDouble(TxtCurrencyValue.Text)), 2);
                        TotBankCharges = TotBankCharges + Math.Round((BankCharges * Convert.ToDouble(TxtCurrencyValue.Text)), 2);
                        TotTDS = TotTDS + Math.Round((TDS * Convert.ToDouble(TxtCurrencyValue.Text)), 2);
                        _Balance = Convert.ToDouble(Math.Round(_InvoiceBal, 2) - (Math.Round(_AmtReceived, 2) + Math.Round(BankCharges, 2) + Math.Round(TDS, 2)));
                        GrdCustomerReceipt.Rows[i].Cells[8].Value = Convert.ToDouble(_Balance);
                        TotalReceivedAmount = TotalReceivedAmount + (_AmtReceived + BankCharges + TDS);
                    }
                    TxtTotalAmount1.Text = Math.Round(TotalReceivedAmount, 2).ToString();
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable_Read();
                GrdCustRecptInn.Visible = false;
                GrdCustomerReceipt.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelInn_Click(object sender, EventArgs e)
        {
            try
            {
                GrdCustRecptInn.Visible = false;
                GrdCustomerReceipt.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustomerReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value)))
                {
                    if (GrdCustomerReceipt.CurrentCell.ColumnIndex == 9)
                    {
                        TxtInvoiceNo.Text = Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value);
                        TxtInvoiceDate.Text = Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[1].Value);
                        TxtInvoiceAmount.Text = (Convert.ToDouble(GrdCustomerReceipt.CurrentRow.Cells[4].Value) + Convert.ToDouble(GrdCustomerReceipt.CurrentRow.Cells[5].Value) + Convert.ToDouble(GrdCustomerReceipt.CurrentRow.Cells[6].Value)).ToString();
                        GrdCustomerReceipt.Visible = false;
                        GrdCustRecptInn.Visible = true;

                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");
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

        private void GrdSCustomerReceipt_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSCustomerReceipt.CurrentCell.ColumnIndex == 5)
                    {
                        FrmCustomerReceipt_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP2.Enabled = false;
                        string Rece = Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value);
                        //string[] ReceiptN;
                       // ReceiptN = Rece.Split("/".ToCharArray());
                        TxtReceiptNo.Text = Rece.Substring(6);
                      // TxtAccountYear.Text = ReceiptN[1];                               
                        DisplayHeaderTable("SelectHd");
                        DisplayDtTable("SelectDt");
                        DisplayInner(Rece, "SelectDtInner");
                        TbCtrlCustomerReceipt.SelectedTab = Add;
                       // TxtCustName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSCustomerReceipt.CurrentCell.ColumnIndex == 6)
                    {
                        FrmCustomerReceipt_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectCustomerReceipt(Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value), "Delete","","","");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value), "GCS", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdCustRecptInn.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ReceiptNo"].ToString() == txtCodeGen.Text + TxtReceiptNo.Text + "/" + TxtAccountYear.Text.Trim()) & (DtData1.Rows[inti]["InvoiceNo"].ToString() == Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value)))
                            {
                                GrdCustRecptInn.Rows.Add();

                                if (DataTab.Rows[inti]["ChkSelect"].ToString() == "1")
                                {
                                    GrdCustRecptInn.Rows[intr].Cells[5].Value = true;
                                }
                                else
                                {
                                    GrdCustRecptInn.Rows[intr].Cells[5].Value = false;
                                }
                                GrdCustRecptInn.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReptNo"].ToString();
                                GrdCustRecptInn.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["ReptDate"]).ToString("dd/MM/yyyy");
                                GrdCustRecptInn.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["BankName"].ToString();
                                GrdCustRecptInn.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["CheckDD"].ToString();
                                GrdCustRecptInn.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Amount"].ToString();
                                GrdCustRecptInn.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["BillAmount"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace str = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = str.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlCustomerReceipt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlCustomerReceipt.SelectedTab.Text == "Edit")
                {
                    GrdCustomerReceipt.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
                        ChkWithoutProject.Enabled = true;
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

        private void FillGrid()
        {
            try
            {
                GrdSCustomerReceipt.Rows.Clear();
                dt = BL.SelectCustomerReceipt("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSCustomerReceipt.Rows.Add();
                        GrdSCustomerReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["ReceiptNo"].ToString();
                        GrdSCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReceiptDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSCustomerReceipt.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                        GrdSCustomerReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                        GrdSCustomerReceipt.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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

        private void TxtSReceiptNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Receipt");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtSReceiptNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Receipt");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtSReceiptNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSReceiptNo.Text != "")
                {
                    dt = BL.SelectCustomerReceipt(TxtSReceiptNo.Text, "TextChanged","", "", "");
                    GrdSCustomerReceipt.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSCustomerReceipt.Rows.Add();
                            GrdSCustomerReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["ReceiptNo"].ToString();
                            GrdSCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReceiptDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSCustomerReceipt.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                            GrdSCustomerReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                            GrdSCustomerReceipt.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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

        private void TxtSReceiptNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReceiptNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSReceiptNo, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReceiptNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Receipt");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        public void DisplayHeaderTable(String Type)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                string SReceiptNo = Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value);
                dt = BL.SelectCustomerReceipt(SReceiptNo, "SelectHd", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtReceiptDate.Text = Convert.ToDateTime(dt.Rows[0]["ReceiptDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtCustomerCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                    TxtAccountYear.Text = dt.Rows[0]["accyear"].ToString();
                    TxtCustomerRefNo.Text = dt.Rows[0]["CustomerRefNo"].ToString();
                    CmbReceiptType.Text = dt.Rows[0]["ReceiptType"].ToString();
                    TxtTotalAmount.Text = dt.Rows[0]["TotalAmount"].ToString();
                    TxtAmountInWords.Text = dt.Rows[0]["AmountInWords"].ToString();
                    TxtAccountCode.Text = dt.Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = dt.Rows[0]["AccountName"].ToString();
                    TxtBankCode.Text = dt.Rows[0]["BankCode"].ToString();
                    TxtBankName.Text = dt.Rows[0]["BankName"].ToString();
                    TxtDDChequeNo.Text = dt.Rows[0]["DDCheque"].ToString();
                    TxtTotalAmount1.Text = dt.Rows[0]["TotalAmount1"].ToString();
                    TxtNaration.Text = dt.Rows[0]["Narration"].ToString();
                    TxtAgainstInvNo.Text = dt.Rows[0]["AgainstNo"].ToString();
                    TxtNEFTNo.Text = dt.Rows[0]["NEFTNo"].ToString();
                    TxtProjectCode.Text = dt.Rows[0]["ProjectCode"].ToString();
                    TxtProjectName.Text = SW.SWGet_Name("ProjectName", "Tbl_ProjectMaster", "ProjectCode", dt.Rows[0]["ProjectCode"].ToString());
                    TxtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                    TxtCurrencyType.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", dt.Rows[0]["CurrencyCode"].ToString());
                    TxtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                    TxtTotatlNRValue.Text = dt.Rows[0]["TotalINRValue"].ToString();
                    if (dt.Rows[0]["WithoutProject"].ToString() == "1")
                    {
                        ChkWithoutProject.Checked = true;
                    }
                    else
                    {
                        ChkWithoutProject.Checked = false;
                    }
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dt.Rows[0]["CancelReason"].ToString();
                    ChkWithoutProject.Enabled = false;
                    CurrencyFlag = dt.Rows[0]["CurrencyFlag"].ToString();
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

       
        public void DisplayDtTable(String Type)
        {
            try
            {
                GrdCustomerReceipt.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                string SReceiptNo = Convert.ToString(GrdSCustomerReceipt.CurrentRow.Cells[0].Value);
                dt = BL.SelectCustomerReceipt(SReceiptNo, "SelectDt", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdCustomerReceipt.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCustomerReceipt.Rows.Add();
                        GrdCustomerReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdCustomerReceipt.Rows[i].Cells[2].Value = dt.Rows[i]["InvoiceAmount"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["BalanceAmount"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[4].Value = dt.Rows[i]["AmountReceived"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[5].Value = dt.Rows[i]["BankCharges"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[6].Value = dt.Rows[i]["TDS"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[7].Value = dt.Rows[i]["ForexChanges"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[8].Value = dt.Rows[i]["Balance"].ToString();
                        if (dt.Rows[1]["ChkSelect"].ToString() == "1")
                        {
                            GrdCustomerReceipt.Rows[i].Cells[9].Value = true;
                        }
                        else
                        {
                            GrdCustomerReceipt.Rows[i].Cells[9].Value = false;
                        }
                        GrdCustomerReceipt.Rows[i].Cells[11].Value = dt.Rows[i]["Division"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[12].Value = dt.Rows[i]["Remarks"].ToString();
                    }
                }
                DataTable SelectDtData = new DataTable();
                string recep = txtCodeGen.Text + TxtReceiptNo.Text;
                SelectDtData = BL.SelectCustReceip1(TxtProjectCode.Text, "", "Disdt", recep);
                //String StrSql = "Select * from ViwInvoiceReceipBal Where CustomerCode='" + TxtCustomerCode.Text + "' And ProjectCode In ('"+TxtProjectCode.Text+"','') And Balance>0 And InvoiceNo Not In (Select InvoiceNo from Tbl_CustomerReceiptDt Where ReceiptNo='" + txtCodeGen.Text + TxtReceiptNo.Text + "')";
                //GrdCustomerReceipt.Rows.Clear();
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdCustomerReceipt.Rows.Add();
                    GrdCustomerReceipt.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["InvoiceNo"].ToString();
                    GrdCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdCustomerReceipt.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["InvoiceAmount"].ToString();
                    GrdCustomerReceipt.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Balance"].ToString();
                    i += 1;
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

        public void DisplayInner(String Rece, String Type)
        {
            DtData1 = BL.SelectCustomerReceipt(Rece, Type,"","","");            
        }
        private void CmbReceiptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbReceiptType.Text == "Cash" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    GrpAcc.Visible = true;
                    GrpCheque.Visible = false;
                    TxtAccountCode.Tag = "S Account Code";
                    TxtBankCode.Tag = "";
                }
                else if (CmbReceiptType.Text == "Cheque" || CmbReceiptType.Text == "Advance(Cheque)")
                {
                    LblDDChequeNo.Visible = true;
                    TxtDDChequeNo.Visible = true;
                    TxtBankCode.Tag = "S Bank Code";
                    TxtDDChequeNo.Tag = "S DD Cheque No";
                    TxtAccountCode.Tag = "";
                    LblNEFT.Visible = false;
                    TxtNEFTNo.Visible = false;
                    GrpCheque.Visible = true;
                    GrpAcc.Visible = false;
                }
                else if (CmbReceiptType.Text == "NEFT")
                {
                    LblDDChequeNo.Visible = false;
                    TxtDDChequeNo.Visible = false;
                    TxtDDChequeNo.Tag = "";
                    TxtAccountCode.Tag = "";
                    TxtBankCode.Tag = "S Bank Code";
                    LblNEFT.Visible = true;
                    TxtNEFTNo.Visible = true;
                    GrpCheque.Visible = true;
                    GrpAcc.Visible = false;
                }
                else
                {
                    GrpAcc.Visible = false;
                    GrpCheque.Visible = false;
                    TxtBankCode.Tag = "";
                    TxtAccountCode.Tag = "";
                }

                if (CmbReceiptType.Text == "Advance Adjustment" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    TxtAgainstInvNo.Text = "";
                }
                else if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    TxtNaration.Text = "Advance payment received";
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
                SW.SWNumeric(TxtTotalAmount.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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
     
        private void GrdSCustomerReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCustomerReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCustomerReceipt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCustomerReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustomerReceipt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustomerReceipt, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdCustomerReceipt);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustomerReceipt.Rows.Insert(GrdCustomerReceipt.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustomerReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustomerReceipt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCustomerReceipt.CurrentCell.ColumnIndex == 4)
                {
                    if (SW.ValidateForm(this) == false)
                    {
                        return;
                    }
                }
                if (Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value) == null)
                {
                    GrdCustomerReceipt.CurrentRow.Cells[4].ReadOnly = true;
                    GrdCustomerReceipt.CurrentRow.Cells[5].ReadOnly = true;
                    GrdCustomerReceipt.CurrentRow.Cells[6].ReadOnly = true;
                    GrdCustomerReceipt.CurrentRow.Cells[7].ReadOnly = true;
                    GrdCustomerReceipt.CurrentRow.Cells[12].ReadOnly = true;
                }
                else
                {
                    GrdCustomerReceipt.CurrentRow.Cells[4].ReadOnly = false;
                    GrdCustomerReceipt.CurrentRow.Cells[5].ReadOnly = false;
                    GrdCustomerReceipt.CurrentRow.Cells[6].ReadOnly = false;
                    GrdCustomerReceipt.CurrentRow.Cells[7].ReadOnly = false;
                    GrdCustomerReceipt.CurrentRow.Cells[12].ReadOnly = false;
                }
                LblRowInsert.Visible = true;
                if (GrdCustomerReceipt.RowCount > 1)
                {
                    LblDeleterow.Visible = true;
                }
                else
                {
                    LblDeleterow.Visible = false;
                }
                for (int i = 0; i < GrdCustomerReceipt.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdCustomerReceipt.Rows[i].Cells[4].Value) > 0)
                    {
                        GrdCustomerReceipt.Rows[i].Cells[9].Value = true;
                    }
                    else
                    {
                        GrdCustomerReceipt.Rows[i].Cells[9].Value = false;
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

        private void GrdCustomerReceipt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSReceiptNo.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();                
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

        private void GrdCustRecptInn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustRecptInn, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    String InvoiceNo;
                    InvoiceNo = Convert.ToString(GrdCustomerReceipt.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdCustRecptInn);
                    InnerDataDelF2(DtData1, InvoiceNo);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustomerReceipt.Rows.Insert(GrdCustRecptInn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustRecptInn);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustRecptInn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInnF3Inst.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustRecptInn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {              
                LblInnF3Inst.Visible = true;
                if (GrdCustomerReceipt.RowCount > 1)
                {
                    LblInnF2Del.Visible = true;
                }
                else
                {
                    LblInnF2Del.Visible = false;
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

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (StrAction == "Save")
                        {
                            Callsearch("Cust");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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
                    if (StrAction == "Save")
                    {
                        Callsearch("Cust");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Cust");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtCustomerCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.VisibleF1Hlp(Lbls2, LblHelp, 0);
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

        private void TxtCustomerCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ACCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ACCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ACCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtAccountCode, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ACCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtBankCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ACCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtBankCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ACCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtBankCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtBankCode, LblHelp2, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AddInvoiceNo()
        {
            try
            {
                string InvNo;
                string AddInvNo = "";
                for (int i = 0; i < GrdCustomerReceipt.RowCount - 1; i++)
                {

                    String Chkselect = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[9].Value);
                    if (Chkselect == "True")
                    {
                        Chkselect = "1";
                    }
                    else
                    {
                        Chkselect = "0";
                    }
                    InvNo = Convert.ToString(GrdCustomerReceipt.Rows[i].Cells[0].Value);
                    if (Convert.ToInt16(Chkselect) == 1)
                    {
                        if (i == 0)
                        {
                            AddInvNo = InvNo;
                        }
                        else
                        {
                            AddInvNo = AddInvNo + ',' + InvNo;
                        }
                    }
                }
                TxtAgainstInvNo.Text = "Invoice No Against " + AddInvNo;
                TxtNaration.Text = TxtAgainstInvNo.Text;
                if (CmbReceiptType.Text == "Advance Adjustment" || CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    TxtAgainstInvNo.Text = "";
                    TxtNaration.Text = TxtAgainstInvNo.Text;
                }
                else if (CmbReceiptType.Text == "Advance(Cheque)" || CmbReceiptType.Text == "Advance(Cash)")
                {
                    TxtNaration.Text = "Advance payment received";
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

        private void GrdCustomerReceipt_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (GrdCustRecpt.CurrentCell.ColumnIndex == 0)
                //{
                //    Callsearch("PayElememtMaster");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlipOrder");
                //    FrmV.ShowDialog(this);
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtReceiptDate.Text= Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbReceiptType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtFrom.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSReceiptNo.Text == "")
                            {
                                dt = BL.SelectCustomerReceipt("","FromDt","",TxtFrom.Text,TxtTo.Text);
                            }
                            else if (TxtSReceiptNo.Text != "")
                            {
                                dt = BL.SelectCustomerReceipt(TxtSReceiptNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSCustomerReceipt.Rows.Clear();
                            if (dt.Rows.Count>0)
                            {
                               for(int i=0;i<dt.Rows.Count;i++)
                                {
                                    GrdSCustomerReceipt.Rows.Add();
                                    GrdSCustomerReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["ReceiptNo"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReceiptDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSCustomerReceipt.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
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
                        TxtTo.Clear();
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                            {
                                TxtTo.Text = "";
                                TxtTo.Focus();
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
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSReceiptNo.Text == "")
                            {
                                dt = BL.SelectCustomerReceipt("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSReceiptNo.Text != "")
                            {
                                dt = BL.SelectCustomerReceipt(TxtSReceiptNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSCustomerReceipt.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSCustomerReceipt.Rows.Add();
                                    GrdSCustomerReceipt.Rows[i].Cells[0].Value = dt.Rows[i]["ReceiptNo"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReceiptDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSCustomerReceipt.Rows[i].Cells[2].Value = dt.Rows[i]["CustomerCode"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[3].Value = dt.Rows[i]["CustomerName"].ToString();
                                    GrdSCustomerReceipt.Rows[i].Cells[4].Value = dt.Rows[i]["TotalAmount"].ToString();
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
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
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

        private void GrdCustomerReceipt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCustomerReceipt);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReceiptDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_CustomerReceiptHd", "ReceiptDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate != "" && TxtReceiptDate.Text != "")
                    {
                        if (Convert.ToDateTime(TxtReceiptDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtReceiptDate.Text = "";
                            MessageBox.Show("Invalid Date");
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

        private void DTP2_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_CustomerReceiptHd", "ReceiptDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtReceiptDate.Text).ToString("yyMM"), "", "");
                if (strmaxdate != "" && TxtReceiptDate.Text != "")
                {
                    if (Convert.ToDateTime(TxtReceiptDate.Text) < Convert.ToDateTime(strmaxdate))
                    {
                        TxtReceiptDate.Text = "";
                        MessageBox.Show("Invalid Date");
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

        private void TxtCustomerCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkWithoutProject.Checked == true && StrAction=="Save")
                {
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectCustReceip1("", TxtCustomerCode.Text, "CustTextChanged","");
                    //String StrSql = "Select * from ViwInvoiceReceipBal Where InvoiceNo='Openbalance' And CustomerCode='" + TxtCustomerCode.Text + "' And Balance>0";
                    GrdCustomerReceipt.Rows.Clear();
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdCustomerReceipt.Rows.Add();
                        GrdCustomerReceipt.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["InvoiceNo"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdCustomerReceipt.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["InvoiceAmount"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Balance"].ToString();
                    }
                    SubTotal();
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

        private void TxtProjectCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (TxtProjectCode.Text != "")
                    {
                        if (ChkWithoutProject.Checked == false)
                        {
                            DataTable SelectDtData = new DataTable();
                            SelectDtData = BL.SelectCustReceip1(TxtProjectCode.Text, TxtCustomerCode.Text, "ProjTextChanged","");
                           //String StrSql = "Select * from ViwInvoiceReceipBal Where CustomerCode='" + TxtCustomerCode.Text + "' And ProjectCode In ('" + TxtProjectCode.Text + "','') And Balance>0";
                            GrdCustomerReceipt.Rows.Clear();
                            for (int i = 0; i < SelectDtData.Rows.Count; i++)
                            {
                                GrdCustomerReceipt.Rows.Add();
                                GrdCustomerReceipt.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["InvoiceNo"].ToString();
                                GrdCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                                GrdCustomerReceipt.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["InvoiceAmount"].ToString();
                                GrdCustomerReceipt.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Balance"].ToString();
                            }
                            SubTotal();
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

        private void TxtProjectCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (ChkWithoutProject.Checked == false)
                    {
                        Callsearch("ProjectMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtProjectCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (ChkWithoutProject.Checked == false)
                    {
                        SW.VisibleF1Hlp(LblS5, LblHelp, 0);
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

        private void TxtProjectCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (StrAction == "Save")
                        {
                            if (ChkWithoutProject.Checked == false)
                            {
                                Callsearch("ProjectMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
                                FrmV.ShowDialog(this);
                            }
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

        private void TxtProjectCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (StrAction == "Save")
                    {
                        if (ChkWithoutProject.Checked == false)
                        {
                            Callsearch("ProjectMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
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

        private void TxtProjectCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrencyValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtCurrencyValue.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrencyValue_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtCurrencyValue.Text == "") TxtCurrencyValue.Text = "0.00";
                if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
                Double a = Math.Round(Convert.ToDouble(TxtCurrencyValue.Text) * Convert.ToDouble(TxtTotalAmount1.Text), 3);
                Double b = Math.Round(a, 2, MidpointRounding.AwayFromZero);
                TxtTotatlNRValue.Text = b.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalAmount1_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtCurrencyValue.Text == "") TxtCurrencyValue.Text = "0.00";
                if (TxtTotalAmount1.Text == "") TxtTotalAmount1.Text = "0.00";
                Double a = Math.Round(Convert.ToDouble(TxtCurrencyValue.Text) * Convert.ToDouble(TxtTotalAmount1.Text),3);
                Double b = Math.Round(a, 2, MidpointRounding.AwayFromZero);
                TxtTotatlNRValue.Text = b.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                BankCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtBankCode.Text);
                if (TxtBankCode.Text == "A00037")
                {
                    CrEntryCode = "A00092";
                }
                else if (TxtBankCode.Text == "A00035")
                {
                    CrEntryCode = "A00093";
                }
                else if (TxtBankCode.Text == "A00036")
                {
                    CrEntryCode = "A00094";
                }
                else if (TxtBankCode.Text == "A00043")
                {
                    CrEntryCode = "A00095";
                }
                else
                {
                    CrEntryCode = "";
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

        private void TxtCurrencyCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtCurrencyCode.Text == "INR")
                {
                    TxtCurrencyValue.Text = "1.00";
                }
                else
                {
                    TxtCurrencyValue.Text = "0.00";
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

        private void ChkWithoutProject_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkWithoutProject.Checked == true)
                {
                    TxtProjectCode.Tag = "";
                    TxtCurrencyType.Tag = "S Currency Type";
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectCustReceip1("",TxtCustomerCode.Text,"CustTextChanged","");
                    //String StrSql = "Select * from ViwInvoiceReceipBal Where InvoiceNo='Openbalance' And CustomerCode='" + TxtCustomerCode.Text + "' And Balance>0";
                    GrdCustomerReceipt.Rows.Clear();
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdCustomerReceipt.Rows.Add();
                        GrdCustomerReceipt.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["InvoiceNo"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[1].Value = Convert.ToDateTime(SelectDtData.Rows[i]["InvoiceDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdCustomerReceipt.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["InvoiceAmount"].ToString();
                        GrdCustomerReceipt.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Balance"].ToString();
                    }
                    SubTotal();
                }
                else
                {
                    TxtProjectCode.Tag = "S Project Code";
                    TxtCurrencyType.Tag = "";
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

        private void TxtCurrencyType_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (ChkWithoutProject.Checked == true)
                    {
                        Callsearch("CurrencyMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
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

        private void TxtCurrencyType_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    if (ChkWithoutProject.Checked == true)
                    {
                        SW.VisibleF1Hlp(TxtCurrencyType, LblHelp, 0);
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

        private void TxtCurrencyType_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (StrAction == "Save")
                        {
                            if (ChkWithoutProject.Checked == true)
                            {
                                Callsearch("CurrencyMaster");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
                                FrmV.ShowDialog(this);
                            }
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

        private void TxtCurrencyType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (StrAction == "Save")
                    {
                        if (ChkWithoutProject.Checked == true)
                        {
                            Callsearch("CurrencyMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustomerReceipt");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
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

        private void TxtCurrencyType_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustomerReceipt_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Customer Receipt", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Customer Receipt", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
    }
}
