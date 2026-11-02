using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;
using System.Configuration;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class FrmReceipts : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
        string FileExtension = "";
        String UplodeFile = "";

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

        public FrmReceipts()
        {
            InitializeComponent();
        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (MdlAuto.Accounts == 0)
                {
                    IncNo = SW.SWGetMaxCode("Tbl_ReceiptHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    TxtReceiptNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtReceiptDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                else if (MdlAuto.Accounts == 1)
                {
                    IncNo = SW.SWGetMaxCode("Tbl_paymentHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    TxtReceiptNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtReceiptDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
            }
        }

        private void FrmReceipts_Load(object sender, EventArgs e)
        {
            if (MdlAuto.Accounts == 0)
            {
                this.Text = "Receipt";
                LblInvNo.Visible = true;
                LblInvDt.Visible = true;
                LblCustCode.Visible = true;
                LblCustName.Visible = true;
                LblReceiptType.Visible = true;
                LblSReceipt.Visible = true;
                LblsCustcode.Visible = true;

                LblPayment.Visible = false;
                LblPayDate.Visible = false;
                LblPartyName.Visible = false;
                LblParty.Visible = false;
                LblPayType.Visible = false;
                LblsPayno.Visible = false;
                LblsPartyName.Visible = false;
                FlxReceipt.Cols["NEFT"].Visible = false;
                TxtCustCode.Enabled = true;

            }
            else if (MdlAuto.Accounts == 1)
            {
                this.Text = "Payment";
                LblPayment.Visible = true;
                LblPayDate.Visible = true;
                LblPartyName.Visible = true;
                LblParty.Visible = true;
                LblPayType.Visible = true;
                LblsPayno.Visible = true;
                LblsPartyName.Visible = true;
                LblInvNo.Visible = false;
                LblInvDt.Visible = false;
                LblCustCode.Visible = false;
                LblCustName.Visible = false;
                LblReceiptType.Visible = false;
                LblSReceipt.Visible = false;
                LblsCustcode.Visible = false;
                FlxReceipt.Cols["NEFT"].Visible = false;
                TxtCustCode.Enabled = true;
            }
        }

        private void CmbReceiptType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbReceiptType.Text == "Cash")
            {
                groupBox1.Visible = false;
            }
            else if (CmbReceiptType.Text == "Adjustment")
            {
                groupBox1.Visible = false;
            }
            else if (CmbReceiptType.Text == "Cheque")
            {
                LblCheque.Visible = true;
                LblUTR.Visible = false;
                groupBox1.Visible = true;
            }
            else if (CmbReceiptType.Text == "NEFT")
            {
                LblCheque.Visible = false;
                LblUTR.Visible = true;
                groupBox1.Visible = true;
            }
        }

        private void FlxReceipt_MouseClick(object sender, MouseEventArgs e)
        {
            int SelectedRow = FlxReceipt.Row;
            if (SelectedRow > 0)
            {
                if (Convert.ToString(FlxReceipt[SelectedRow, "BillNo"]) != "")
                {
                    if (FlxReceipt.ColSel == 5)
                    {
                        if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                        {
                            FlxReceipt[SelectedRow, "AmountPaid"] = Convert.ToString(FlxReceipt[SelectedRow, "BalanceAmount"]);
                        }
                        else if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "False")
                        {
                            FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                        }
                        CalTotal();
                    }
                }
            }


            //if (FlxReceipt.Rows.Count > 0)
            //{
            //    int SelectedRow = FlxReceipt.Row;
            //    if (Convert.ToString(FlxReceipt[SelectedRow, "BillNo"]) != "")
            //    {
            //        if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
            //        {
            //            FlxReceipt[SelectedRow, "AmountPaid"] = Convert.ToString(FlxReceipt[SelectedRow, "BalanceAmount"]);
            //        }
            //        else if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "False")
            //        {
            //            FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
            //        }
            //    }
            //}
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("ReceiptCallsearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Customer":
                        if (MdlAuto.Accounts == 0)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "Customer", "Customer", "", "", "", "", "", "", "", "", "");
                        }
                        else if (MdlAuto.Accounts == 1)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "Party", "Customer", "", "", "", "", "", "", "", "", "");
                        }
                        break;
                    case "BillNo":
                        if (MdlAuto.Accounts == 0)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "BillNo", "BillNo", TxtSCustCode.Text, DTP3.Text, DTP4.Text, "", "", "", "", "", "");
                        }
                        else if (MdlAuto.Accounts == 1)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "PBillNo", "BillNo", TxtSCustCode.Text, DTP3.Text, DTP4.Text, "", "", "", "", "", "");
                        }
                        break;
                    case "SCustomerCode":
                        if (MdlAuto.Accounts == 0)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "SCustomerCode", "SCustomerCode", TxtSbillNo.Text, DTP3.Text, DTP4.Text, "", "", "", "", "", "");
                        }
                        else if (MdlAuto.Accounts == 1)
                        {
                            SW.SWComSearch("ReceiptCallsearch", "PCustomerCode", "SCustomerCode", TxtSbillNo.Text, DTP3.Text, DTP4.Text, "", "", "", "", "", "");
                        }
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
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;
                    case "Customer":
                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        TxtTDSPer.Text = SW.SWGet_Name("TDSPer", "ViwAllVendors", "CustomerCode", FrmViewNew.listvar);
                        DataTable dt = new DataTable();
                        if (MdlAuto.Accounts == 0)
                        {
                            dt = BL.SelectReceipt("BillDetails", "", FrmViewNew.listvar, "", "");
                        }
                        else if (MdlAuto.Accounts == 1)
                        {
                            dt = BL.SelectReceipt("PaymentDetails", "", FrmViewNew.listvar, "", "");
                        }

                        FlxReceipt.Rows.Count = 1;
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                //  FlxReceipt.Rows.Add();
                                FlxReceipt.Rows.Count += 1;
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "SlNo"] = i + 1;
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "BillNo"] = Convert.ToString(dt.Rows[i]["InvoiceNo"]);
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "BillDate"] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "BillAmount"] = Convert.ToString(dt.Rows[i]["BillAmount"]);
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "BalanceAmount"] = Convert.ToString(dt.Rows[i]["RoundAmount"]);
                                FlxReceipt[FlxReceipt.Rows.Count - 1, "VoucherNo"] = Convert.ToString(dt.Rows[i]["VoucherNo"]);
                            }
                            SW.SWRowHeaderNoComp(FlxReceipt);
                        }

                        break;
                    case "BillNo":
                        TxtSbillNo.Text = FrmViewNew.listvar;
                        break;
                    case "SCustomerCode":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtsCusName.Text = FrmViewNew.ListSubVar;
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxReceipt_LeaveCell(object sender, EventArgs e)
        {
            //CalTotal();
            check();
            if (FlxReceipt.Rows.Count > 1)
            {
                int SelectedRow = FlxReceipt.Row;
                if (SelectedRow > 0)
                {
                    if (Convert.ToString(FlxReceipt[SelectedRow, "BillNo"]) != "")
                    {
                        if (FlxReceipt.ColSel == 7)
                        {
                            if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                            {
                                if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "")
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                    {
                                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]))
                                        {
                                            MessageBox.Show("Paid Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                            FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                                            FlxReceipt.StartEditing(SelectedRow, 7);
                                        }
                                    }
                                    if (MdlAuto.Accounts == 0)
                                    {
                                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > 0)
                                        {
                                            FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]);
                                        }
                                    }
                                }
                            }
                        }
                        if (MdlAuto.Accounts == 1)
                        {
                            if (FlxReceipt.ColSel == 8)
                            {
                                if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "NEFT"]) != "")
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                    {
                                        if ((Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"])) > (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"])))
                                        {
                                            MessageBox.Show("Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                            FlxReceipt[SelectedRow, "NEFT"] = "0.00";
                                            FlxReceipt.StartEditing(SelectedRow, 8);
                                        }
                                    }
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) > 0)
                                    {
                                        FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                                    }
                                }

                            }
                        }
                        //if (FlxReceipt.ColSel == 5)
                        //{
                        //    if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                        //    {
                        //        FlxReceipt[SelectedRow, "AmountPaid"] = Convert.ToString(FlxReceipt[SelectedRow, "BalanceAmount"]);
                        //    }
                        //    else if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "False")
                        //    {
                        //        FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                        //    }
                        //}
                    }
                }
                for (int i = 1; i < FlxReceipt.Rows.Count; i++)
                {
                    //if (Convert.ToString(FlxReceipt[i, "Select"]) == "True")
                    //{
                    FlxReceipt[i, "Balance"] = Convert.ToDouble(FlxReceipt[i, "BillAmount"]) - (Convert.ToDouble(FlxReceipt[i, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[i, "NEFT"]));
                    //}

                }
            }


        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                FrmV.Show(this);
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
                int count = 0;
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (CmbReceiptType.Text == "Cheque")
                {
                    TxtChequeNo.Tag = "S Cheque No";
                    TxtBankName.Tag = "S Bank Name";
                }
                else if (CmbReceiptType.Text == "NEFT")
                {
                    TxtChequeNo.Tag = "S UTR No";
                    TxtBankName.Tag = "S Bank Name";
                }
                else
                {
                    TxtChequeNo.Tag = "";
                    TxtBankName.Tag = "";
                }
                if (MdlAuto.Accounts == 0)
                {
                    TxtCustCode.Tag = "S Customer Code";
                    CmbReceiptType.Tag = "S Receipt Type";
                }
                else if (MdlAuto.Accounts == 1)
                {
                    TxtCustCode.Tag = "S Party Code";
                    CmbReceiptType.Tag = "S Payment Type";

                }
                //if (CmbReceiptType.Text == "Cheque")
                //{
                //    if (TxtChequeNo.Text == "")
                //    {
                //        MessageBox.Show("Cheque No sholud Not be Empty", SW.strCompanyName);
                //        TxtChequeNo.Focus();
                //        return;
                //    }
                //    if (TxtBankName.Text == "")
                //    {
                //        MessageBox.Show("Bank Name sholud Not be Empty", SW.strCompanyName);
                //        TxtBankName.Focus();
                //        return;
                //    }
                //}
                //if( CmbReceiptType.Text == "NEFT")
                //{
                //    if (TxtChequeNo.Text == "")
                //    {
                //        MessageBox.Show("UTR No sholud Not be Empty", SW.strCompanyName);
                //        TxtChequeNo.Focus();
                //        return;
                //    }
                //    if (TxtBankName.Text == "")
                //    {
                //        MessageBox.Show("Bank Name sholud Not be Empty", SW.strCompanyName);
                //        TxtBankName.Focus();
                //        return;
                //    }
                //}

                if (SW.ValidateForm(this))
                {
                    if (FlxReceipt.Rows.Count > 1)
                    {
                        if (FlxReceipt.Rows.Count > 0 && FlxReceipt.Cols.Count > 0)
                        {
                            for (int i = 1; i < FlxReceipt.Rows.Count; i++)
                            {

                                if (Convert.ToString(FlxReceipt[i, 5]) == "True")
                                {
                                    count = count + 1;
                                }
                                else
                                {
                                    count = count + 0;
                                }

                            }
                        }
                        if (count == 0)
                        {
                            MessageBox.Show("Please Select Any One Bill No", SW.strCompanyName);
                            FlxReceipt.Select(1, 5);
                            return;
                        }
                        //if (SW.SWFlxGridValidate(FlxReceipt))
                        //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }

                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            if (MdlAuto.Accounts == 0)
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
                    InsertTable(StrFlagtype);
                }
            }
            else if (MdlAuto.Accounts == 1)
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert1";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update1";
                    InsertTable(StrFlagtype);
                }
            }
        }
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (MdlAuto.Accounts == 0)
                    {
                        IncNo = SW.SWGetMaxCode("Tbl_ReceiptHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                        TxtReceiptNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                        //TxtReceiptDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    }
                    else if (MdlAuto.Accounts == 1)
                    {
                        IncNo = SW.SWGetMaxCode("Tbl_paymentHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                        TxtReceiptNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                        //TxtReceiptDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    }
                }
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtReceiptNo.Text + "/" + TxtAccYear.Text;
            if (StrAction == "Update")
            {
                com = TxtLocationCode.Text + TxtReceiptNo.Text + "/" + TxtAccYear.Text;
            }

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ReceiptNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("BalanceAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("TDSAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Select1", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmountPaid", typeof(String)));
            DtData.Columns.Add(new DataColumn("Balance", typeof(String)));
            DtData.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("NEFT", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNO", typeof(int)));

            for (int i = 0; i < FlxReceipt.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxReceipt[i + 1, 5]) == "True")
                {
                    DRow = DtData.NewRow();
                    DRow["ReceiptNo"] = Convert.ToString(com);
                    DRow["BillNo"] = Convert.ToString(FlxReceipt[i + 1, 1]);
                    DRow["BillDate"] = Convert.ToString(FlxReceipt[i + 1, 2]);
                    DRow["BillAmount"] = Convert.ToString(FlxReceipt[i + 1, 3]);
                    DRow["BalanceAmount"] = Convert.ToString(FlxReceipt[i + 1, 4]);
                    if (Convert.ToString(FlxReceipt[i + 1, 5]) == "True")
                    {
                        DRow["Select1"] = "1";
                    }
                    else
                    {
                        DRow["Select1"] = "0";
                    }
                    DRow["TDSAmount"] = Convert.ToString(FlxReceipt[i + 1, 6]);
                    DRow["AmountPaid"] = Convert.ToString(FlxReceipt[i + 1, 7]);
                    DRow["Balance"] = Convert.ToString(FlxReceipt[i + 1, 9]);
                    DRow["VoucherNo"] = Convert.ToString(FlxReceipt[i + 1, 10]);
                    DRow["NEFT"] = Convert.ToString(FlxReceipt[i + 1, 8]);
                    DRow["SlNO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

            }
            DtInsert = BL.ReceiptInsert(Type, TxtLocationCode.Text, com.ToString(), TxtReceiptDate.Text, TxtCustCode.Text, CmbReceiptType.Text, TxtChequeNo.Text, TxtBankName.Text, TxtNarration.Text, TxtTotalAmount.Text, TxtBalanceAmount.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), MdlAuto.SystemIP, MdlAuto.StrAccYearNew, DtAllocate, IncNo.ToString(), TxtTDSPer.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxReceipt.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                if (MdlAuto.Accounts == 0)
                {
                    SW.SetFunctionalrights("Accounts", "Receipts");
                }
                else if (MdlAuto.Accounts == 1)
                {
                    SW.SetFunctionalrights("Accounts", "Payments");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void check()
        {
            for (int i = 0; i < FlxReceipt.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxReceipt[i + 1, 6]) == "")
                {
                    FlxReceipt[i + 1, 6] = "0.00";
                }
                if (Convert.ToString(FlxReceipt[i + 1, 8]) == "")
                {
                    FlxReceipt[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(FlxReceipt[i + 1, 7]) == "")
                {
                    FlxReceipt[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(FlxReceipt[i + 1, 9]) == "")
                {
                    FlxReceipt[i + 1, 9] = "0.00";
                }
            }
        }

        private void SubTotal()
        {
            check();
            Double _PaidAmount = 0, _Balance = 0;
            for (int i = 0; i < FlxReceipt.Rows.Count - 1; i++)
            {
                _PaidAmount = _PaidAmount + Convert.ToDouble(FlxReceipt[i + 1, 7]);
                if (Convert.ToString(FlxReceipt[i + 1, 5]) == "True")
                {
                    _Balance = _Balance + Convert.ToDouble(FlxReceipt[i + 1, 9]);
                }
            }
            TxtTotalAmount.Text = _PaidAmount.ToString();
            TxtBalanceAmount.Text = _Balance.ToString();

        }

        private void FlxReceipt_Validated(object sender, EventArgs e)
        {
            check();
            SubTotal();
            if (FlxReceipt.Rows.Count > 1)
            {
                int SelectedRow = FlxReceipt.Row;
                if (Convert.ToString(FlxReceipt[SelectedRow, "BillNo"]) != "")
                {
                    if (FlxReceipt.ColSel == 7)
                    {
                        if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                        {
                            if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "")
                            {
                                if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]))
                                    {
                                        MessageBox.Show("Paid Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                        FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                                        FlxReceipt.StartEditing(SelectedRow, 7);
                                    }
                                }
                                if (MdlAuto.Accounts == 0)
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > 0)
                                    {
                                        FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]);
                                    }
                                }
                            }
                        }
                    }
                    if (MdlAuto.Accounts == 1)
                    {
                        if (FlxReceipt.ColSel == 8)
                        {
                            if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "NEFT"]) != "")
                            {
                                if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                {
                                    if ((Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"])) > (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"])))
                                    {
                                        MessageBox.Show("Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                        FlxReceipt[SelectedRow, "NEFT"] = "0.00";
                                        FlxReceipt.StartEditing(SelectedRow, 8);
                                    }
                                }
                                if ((Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"])) > 0)
                                {
                                    FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                                }
                            }

                        }
                    }
                    if (FlxReceipt.ColSel == 5)
                    {
                        if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                        {
                            FlxReceipt[SelectedRow, "AmountPaid"] = Convert.ToString(FlxReceipt[SelectedRow, "BalanceAmount"]);
                        }
                        else if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "False")
                        {
                            FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                        }
                    }
                }
                for (int i = 1; i < FlxReceipt.Rows.Count; i++)
                {
                    if (Convert.ToString(FlxReceipt[i, "Select"]) == "True")
                    {
                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) > 0)
                        {
                            FlxReceipt[i, "Balance"] = Convert.ToDouble(FlxReceipt[i, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[i, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[i, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                        }
                    }

                }
            }

        }

        private void Btn1Cancel_Click(object sender, EventArgs e)
        {
            try
            {
                CmbReceiptType.SelectedIndex = -1;
                groupBox1.Visible = false;
                SW.SWCntrlsClear(this);
                FlxReceipt.Rows.Count = 1;
                CodeGen();
                TxtLocationCode.Focus();
                TxtCustCode.Enabled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid(string Event)
        {
            //FlxSReceipt.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid")
            {
                if (MdlAuto.Accounts == 0)
                {
                    dt = BL.SelectReceipt("FillGrid", MdlAuto.StrAccYearNew, "", "", "");
                }
                else if (MdlAuto.Accounts == 1)
                {
                    dt = BL.SelectReceipt("PFillGrid", MdlAuto.StrAccYearNew, "", "", "");
                }
            }

            if (Event == "Get")
            {
                if (MdlAuto.Accounts == 0)
                {
                    dt = BL.SelectReceipt("Get", TxtSbillNo.Text, TxtSCustCode.Text, DTP3.Text, DTP4.Text);
                }
                else if (MdlAuto.Accounts == 1)
                {
                    dt = BL.SelectReceipt("PGet", TxtSbillNo.Text, TxtSCustCode.Text, DTP3.Text, DTP4.Text);
                }

            }
            else if (Event == "ShowAll")
            {
                if (MdlAuto.Accounts == 0)
                {
                    dt = BL.SelectReceipt("FillGrid1", MdlAuto.StrAccYearNew, "", "", "");
                }
                else if (MdlAuto.Accounts == 1)
                {
                    dt = BL.SelectReceipt("PFillGrid1", MdlAuto.StrAccYearNew, "", "", "");
                }
            }

            FillData(dt, Event);
        }
        private void FillData(DataTable dt, String Event)
        {
            try
            {
                //FlxSReceipt.Rows.Count = 1;
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    FlxSReceipt.DataSource = dt;
                    SW.SWRowHeaderNocomp(FlxSReceipt);
                }
                else
                {
                    FlxSReceipt.DataSource = dt;
                    FlxSReceipt.Refresh();
                }

                /* for (int i = 0; i < row; i++)
                 {
                     FlxSReceipt.Rows.Add();
                     FlxSReceipt[i + 1, 1] = dt.Rows[i]["ReceiptNo"].ToString();
                     FlxSReceipt[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ReceiptDate"]).ToString("dd/MM/yyyy");
                     FlxSReceipt[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                     FlxSReceipt[i + 1, 4] = dt.Rows[i]["CustomerName"].ToString();
                 }*/


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String ReceiptNo)
        {
            DataTable DS = new DataTable();
            if (MdlAuto.Accounts == 0)
            {
                DS = BL.SelectReceipt("SelectHD", ReceiptNo, "", "", "");
            }
            else if (MdlAuto.Accounts == 1)
            {
                DS = BL.SelectReceipt("PSelectHD", ReceiptNo, "", "", "");
            }

            if (DS.Rows.Count > 0)
            {
                if (Convert.ToString(DS.Rows[0]["ReceiptDate"]) == "")
                {
                    TxtReceiptDate.Text = "";
                }
                else
                {
                    TxtReceiptDate.Text = (Convert.ToDateTime(DS.Rows[0]["ReceiptDate"]).ToString("dd/MM/yyyy"));
                }
                TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                TxtCustCode.Text = DS.Rows[0]["CustomerCode"].ToString();
                if (MdlAuto.Accounts == 0)
                {
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustomerCode"].ToString());
                }
                else if (MdlAuto.Accounts == 1)
                {
                    TxtCustName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DS.Rows[0]["CustomerCode"].ToString());
                }
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                CmbReceiptType.Text = DS.Rows[0]["ReceiptType"].ToString();
                TxtChequeNo.Text = DS.Rows[0]["ChequeNo"].ToString();
                TxtBankName.Text = DS.Rows[0]["BankName"].ToString();
                TxtNarration.Text = DS.Rows[0]["Narration"].ToString();
                TxtBalanceAmount.Text = DS.Rows[0]["BalanceAmount"].ToString();
                TxtTotalAmount.Text = DS.Rows[0]["TotalAmount"].ToString();
                if (MdlAuto.Accounts == 0)
                {
                    TxtTDSPer.Text = DS.Rows[0]["TDSPer"].ToString();
                }
                else if (MdlAuto.Accounts == 1)
                {
                    TxtTDSPer.Text = DS.Rows[0]["TDSPer"].ToString();
                }
            }
        }

        public void DisplayDtTable(String ReceiptNo)
        {
            DataTable DS = new DataTable();
            if (MdlAuto.Accounts == 0)
            {
                DS = BL.SelectReceipt("SelectDt", ReceiptNo, "", "", "");
            }
            else if (MdlAuto.Accounts == 1)
            {
                DS = BL.SelectReceipt("PSelectDt", ReceiptNo, "", "", "");
            }
            int row = DS.Rows.Count;
            FlxReceipt.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    //if (Convert.ToString(DS.Rows[i]["Select1"]) == "1")
                    {
                        FlxReceipt.Rows.Add();
                        FlxReceipt[i + 1, 1] = Convert.ToString(DS.Rows[i]["BillNo"]);
                        if (Convert.ToString(DS.Rows[i]["BillDate"]) == "")
                        {
                            FlxReceipt[i + 1, 2] = "";
                        }
                        else
                        {
                            FlxReceipt[i + 1, 2] = Convert.ToDateTime(DS.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        FlxReceipt[i + 1, 3] = Convert.ToString(DS.Rows[i]["BillAmount"]);
                        FlxReceipt[i + 1, 4] = Convert.ToString(DS.Rows[i]["BalanceAmount"]);
                        if (Convert.ToString(DS.Rows[i]["Select1"]) == "1")
                        {
                            FlxReceipt[i + 1, 5] = true;
                        }
                        else
                        {
                            FlxReceipt[i + 1, 5] = false;
                        }
                        if (MdlAuto.Accounts == 0)
                        {
                            FlxReceipt[i + 1, 6] = SW.SWGet_NameTwo("TDSAmount", "Tbl_ReceiptDt", "ReceiptNo", ReceiptNo, "BillNo", Convert.ToString(DS.Rows[i]["BillNo"]));
                        }
                        else if (MdlAuto.Accounts == 1)
                        {
                            FlxReceipt[i + 1, 6] = SW.SWGet_NameTwo("TDSAmount", "Tbl_PayMentdt", "PaymentNo", ReceiptNo, "BillNo", Convert.ToString(DS.Rows[i]["BillNo"]));
                        }
                        FlxReceipt[i + 1, 7] = Convert.ToString(DS.Rows[i]["AmountPaid"]);
                        FlxReceipt[i + 1, 9] = Convert.ToString(DS.Rows[i]["Balance"]);
                        FlxReceipt[i + 1, 10] = Convert.ToString(DS.Rows[i]["Voucherno"]);
                        if (MdlAuto.Accounts == 1)
                        {
                            FlxReceipt[i + 1, 8] = Convert.ToString(DS.Rows[i]["NEFT"]);
                        }
                    }


                }
                SW.SWRowHeaderNocomp(FlxReceipt);
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            DTP3.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP4.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP4.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP4.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FillGrid("FillGrid");
            if (MdlAuto.Accounts == 0)
            {
                FlxSReceipt[0, 1] = "Receipt No";
                FlxSReceipt[0, 2] = "Receipt Date";
                FlxSReceipt[0, 3] = "Customer Code";
                FlxSReceipt[0, 4] = "Customer Name";

            }
            else if (MdlAuto.Accounts == 1)
            {
                FlxSReceipt[0, 1] = "Payment No";
                FlxSReceipt[0, 2] = "Payment Date";
                FlxSReceipt[0, 3] = "Party Code";
                FlxSReceipt[0, 4] = "Party Name";
            }
        }

        private void BtnShowall_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid("ShowAll");
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FillGrid("Get");
        }

        private void FlxSReceipt_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlxSReceipt.Row;
                if (FlxSReceipt.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxSReceipt[selectedRow, 1]) != "")
                        {
                            if (FlxSReceipt.ColSel == 5)
                            {
                                // FrmDespatchPlan_Activated("", e);
                                if (MdlAuto.Accounts == 0)
                                {
                                    SW.SetFunctionalrights("Accounts", "Receipts");
                                }
                                else if (MdlAuto.Accounts == 1)
                                {
                                    SW.SetFunctionalrights("Accounts", "Payments");
                                }
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxSReceipt[selectedRow, 1]));
                                String SLocCode = "";
                                TxtCustCode.Enabled = false;
                                if (MdlAuto.Accounts == 0)
                                {
                                    SLocCode = SW.SWGet_Name("LocationCode", "Tbl_ReceiptHd", "ReceiptNo", sp);
                                }
                                else if (MdlAuto.Accounts == 1)
                                {
                                    SLocCode = SW.SWGet_Name("LocationCode", "Tbl_PaymentHd", "PaymentNo", sp);
                                }
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtReceiptNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FlxSReceipt[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlxSReceipt[selectedRow, 1]));
                                tabControl1.SelectedTab = TbAdd;
                                TxtLocationCode.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (FlxSReceipt.ColSel == 6)
                            {
                                if (MdlAuto.Accounts == 0)
                                {
                                    SW.SetFunctionalrights("Accounts", "Receipts");
                                }
                                else if (MdlAuto.Accounts == 1)
                                {
                                    SW.SetFunctionalrights("Accounts", "Payments");
                                }
                                // FrmDespatchPlan_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    if (MdlAuto.Accounts == 0)
                                    {
                                        DeleteDtData = BL.SelectReceipt("Delete", Convert.ToString(FlxSReceipt[selectedRow, 1]), "", "", "");
                                    }
                                    else if (MdlAuto.Accounts == 1)
                                    {
                                        DeleteDtData = BL.SelectReceipt("PDelete", Convert.ToString(FlxSReceipt[selectedRow, 1]), "", "", "");
                                    }
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    //FlxSReceipt.Rows.Count = 1;
                                    //FlxSReceipt.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    FillGrid("FillGrid");
                                    TxtLocationCode.Focus();
                                    CodeGen();
                                }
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

        private void FlxReceipt_Leave(object sender, EventArgs e)
        {
            check();
            if (FlxReceipt.Rows.Count > 1)
            {
                int SelectedRow = FlxReceipt.Row;
                if (SelectedRow > 0)
                {
                    if (Convert.ToString(FlxReceipt[SelectedRow, "BillNo"]) != "")
                    {
                        if (FlxReceipt.ColSel == 6)
                        {
                            if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                            {
                                if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "")
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                    {
                                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]))
                                        {
                                            MessageBox.Show("Paid Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                            FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                                            FlxReceipt.StartEditing(SelectedRow, 6);
                                        }
                                    }
                                    if (MdlAuto.Accounts == 0)
                                    {
                                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) > 0)
                                        {
                                            FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                                        }
                                    }
                                }
                            }
                        }
                        if (MdlAuto.Accounts == 1)
                        {
                            if (FlxReceipt.ColSel == 7)
                            {
                                if (Convert.ToString(FlxReceipt[SelectedRow, "BillAmount"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "" && Convert.ToString(FlxReceipt[SelectedRow, "NEFT"]) != "")
                                {
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"]) > 0)
                                    {
                                        if ((Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"])) > (Convert.ToDouble(FlxReceipt[SelectedRow, "BillAmount"])))
                                        {
                                            MessageBox.Show("Amount Should not be greater than Bill Amount", SW.strCompanyName);
                                            FlxReceipt[SelectedRow, "NEFT"] = "0.00";
                                            FlxReceipt.StartEditing(SelectedRow, 7);
                                        }
                                    }
                                    if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) > 0)
                                    {
                                        FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                                    }
                                }

                            }
                            if ((Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"])) > 0)
                            {
                                FlxReceipt[SelectedRow, "Balance"] = Convert.ToDouble(FlxReceipt[SelectedRow, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                            }
                        }
                        //if (FlxReceipt.ColSel == 5)
                        //{
                        //    if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
                        //    {
                        //        FlxReceipt[SelectedRow, "AmountPaid"] = Convert.ToString(FlxReceipt[SelectedRow, "BalanceAmount"]);
                        //    }
                        //    else if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "False")
                        //    {
                        //        FlxReceipt[SelectedRow, "AmountPaid"] = "0.00";
                        //    }
                        //}
                    }
                }
                for (int i = 1; i < FlxReceipt.Rows.Count; i++)
                {
                    if (Convert.ToString(FlxReceipt[i, "Select"]) == "True")
                    {
                        if (Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "NEFT"]) > 0)
                        {
                            FlxReceipt[i, "Balance"] = Convert.ToDouble(FlxReceipt[i, "BalanceAmount"]) - (Convert.ToDouble(FlxReceipt[i, "AmountPaid"]) + Convert.ToDouble(FlxReceipt[i, "NEFT"]) + Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]));
                        }
                    }

                }
            }

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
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
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            label41.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            label41.Visible = false;
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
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

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtSbillNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BillNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSbillNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    Callsearch("BillNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSbillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    Callsearch("BillNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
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

        private void TxtSbillNo_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSbillNo_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtsCusName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SCustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsCusName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    Callsearch("SCustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsCusName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    Callsearch("SCustomerCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Receipt");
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

        private void TxtsCusName_Enter(object sender, EventArgs e)
        {
            label9.Visible = true;
        }

        private void TxtsCusName_Leave(object sender, EventArgs e)
        {
            label9.Visible = false;
        }

        private void TxtReceiptDate_ValueChanged(object sender, EventArgs e)
        {

        }

        private void BtnAutoGen_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location Code Is Empty");
                return;
            }
            if (TxtCustCode.Text == "")
            {
                MessageBox.Show("Customer Code Is Empty");
                return;
            }
            try
            {
                if (Convert.ToString(FlxReceipt[1, 1]) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        TxtFilePath.Text = file;
                        FileExtension = Path.GetExtension(Convert.ToString(TxtFilePath.Text));
                        ImportExcelDatas(TxtFilePath.Text);
                    }

                    DataTable dt1 = new DataTable();
                    //dt1 = BL.SelectHundiGrnProcess(TxtCustCode.Text,"", "", "FillXcel", "");
                    dt1 = BL.SelectReceipt("FillXcel", "", TxtCustCode.Text, "", "");
                    // dt1 = BL.selectHundiUpload("", "FillXcel", "", "", "", "", "", "");



                    int row = dt1.Rows.Count;
                    if (row > 0 && FlxReceipt.Rows.Count > 0)
                    {

                        for (int j = 0; j < FlxReceipt.Rows.Count - 1; j++)
                        {
                            var results = from myRow in dt1.AsEnumerable()
                                          where myRow.Field<string>("BILLNO") == Convert.ToString(FlxReceipt[j + 1, 1])
                                          select myRow;

                            DataTable Found1 = new DataTable();
                            if (results.Any())
                            {
                                Found1 = results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                FlxReceipt[j + 1, 7] = Convert.ToDouble(Found1.Rows[0]["RECEIPTAMOUNT"].ToString());
                                FlxReceipt[j + 1, 5] = true;

                            }


                        }




                        MessageBox.Show("Excel Sheet Uploaded Successfully");

                    }
                }
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("The Microsoft Jet database engine cannot open the file"))
                {
                    MessageBox.Show("The Excel Sheet Is Already Opened. Please Close All Open Instances Before Uploading");
                }
                else
                {
                    MessageBox.Show(ex.Message);
                }
            }





        }
        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_CustomerReciUpload";
            myexceldataquery = "select CUSTCODE,BILLNO,RECEIPTAMOUNT from [Sheet1$]";

            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);

                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalTotal()
        {
            if (TxtTDSPer.Text != "")
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                int SelectedRow = FlxReceipt.Row;
                String VeTDSLimit = SW.SWGet_Name("chktds", "ViwAllVendors", "CustomerCode", TxtCustCode.Text);

                if (!string.IsNullOrEmpty(VeTDSLimit))
                {

                    //if (FlxReceipt.ColSel == 5)
                    //{


                    check();
                    DataTable TDSLimit = new DataTable();
                    if (MdlAuto.Accounts == 0)
                    {
                        TDSLimit = BL.SelectSupplierMaster(TxtCustCode.Text, "ReceiptTDSLimit", SW.AccountYear(), "", "");

                    }
                    else if (MdlAuto.Accounts == 1)
                    {
                        TDSLimit = BL.SelectSupplierMaster(TxtCustCode.Text, "PaymentTDSLimit", SW.AccountYear(), "", "");
                    }
                    for (int j = 0; j < FlxReceipt.Rows.Count - 1; j++)
                    {
                        Double TDSPer = Convert.ToDouble(TxtTDSPer.Text);
                        //double OverallTDSTotal = Convert.ToDouble(TDSLimit.Rows[0]["TDSLimit"]);
                        //Double Total = Convert.ToDouble(TxtTotalAmount.Text);
                        //Double TCS = OverallTDSTotal + Total;
                        Double TDS = Convert.ToDouble(VeTDSLimit);
                        if (TDS == 1)
                        {
                            if (Convert.ToString(FlxReceipt[j + 1, "Select"]) == "True")
                            {
                                if (Convert.ToString(FlxReceipt[j + 1, "AmountPaid"]) != "")
                                {
                                    Double Amount = Convert.ToDouble(FlxReceipt[j + 1, "BalanceAmount"]);

                                    Double TDSAmount = ((Amount) * TDSPer) / 100;
                                    FlxReceipt[j + 1, "TDSAmount"] = STCOM.STRndFormatNo(TDSAmount, 2).ToString();

                                }


                                if (Convert.ToString(FlxReceipt[j + 1, "TDSAmount"]) != "")
                                {
                                    Double Amount1 = Convert.ToDouble(FlxReceipt[j + 1, "BalanceAmount"]);
                                    Double Amount2 = Convert.ToDouble(FlxReceipt[j + 1, "TDSAmount"]);

                                    Double AmountPaid = Amount1 - Amount2;
                                    FlxReceipt[j + 1, "AmountPaid"] = STCOM.STRndFormatNo(AmountPaid, 2).ToString();

                                }
                            }
                        }
                    }
                }
            }
            //}
        }

        private void TxtFindPartNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = FlxReceipt.Styles["Highlight"];
                if (cs == null)
                {
                    cs = FlxReceipt.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = FlxReceipt.Rows.Fixed; row < FlxReceipt.Rows.Count; row++)
                {
                    for (int col = FlxReceipt.Cols.Fixed; col < FlxReceipt.Cols.Count; col++)
                    {
                        FlxReceipt.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = FlxReceipt.Rows.Fixed; row < FlxReceipt.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(FlxReceipt[row, 1]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(FlxReceipt[row, 2]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(FlxReceipt[row, 10]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = FlxReceipt.Cols.Fixed; col < FlxReceipt.Cols.Count; col++)
                        {
                            FlxReceipt.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    FlxReceipt.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void TxtFindPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                string itemCodeInput = TxtFindPartNo.Text.Trim().ToUpper();

                // Create or get highlight style
                CellStyle cs = FlxReceipt.Styles["Highlight"];
                if (cs == null)
                {
                    cs = FlxReceipt.Styles.Add("Highlight");
                    cs.BackColor = Color.LightGreen;
                    cs.ForeColor = Color.Black;
                }

                // Clear previous highlights
                for (int row = FlxReceipt.Rows.Fixed; row < FlxReceipt.Rows.Count; row++)
                {
                    for (int col = FlxReceipt.Cols.Fixed; col < FlxReceipt.Cols.Count; col++)
                    {
                        FlxReceipt.SetCellStyle(row, col, (string)null); // remove highlight
                    }
                }

                // Skip matching if no input
                if (string.IsNullOrWhiteSpace(itemCodeInput))
                    return;

                int firstMatchRow = -1;

                // Highlight matching rows
                for (int row = FlxReceipt.Rows.Fixed; row < FlxReceipt.Rows.Count; row++)
                {
                    string cellItem = Convert.ToString(FlxReceipt[row, 1]).Trim().ToUpper();
                    string cellCustPartNo = Convert.ToString(FlxReceipt[row, 2]).Trim().ToUpper();
                    string cellOrderNo = Convert.ToString(FlxReceipt[row, 10]).Trim().ToUpper();

                    if (cellItem.Contains(itemCodeInput) || cellCustPartNo.Contains(itemCodeInput) || cellOrderNo.Contains(itemCodeInput))
                    {
                        for (int col = FlxReceipt.Cols.Fixed; col < FlxReceipt.Cols.Count; col++)
                        {
                            FlxReceipt.SetCellStyle(row, col, cs);
                        }

                        if (firstMatchRow == -1)
                            firstMatchRow = row;
                    }
                }

                // Scroll to the first match
                if (firstMatchRow != -1)
                {
                    FlxReceipt.Select(firstMatchRow, 9);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        //    check();
        //    if (TxtTDSPer.Text != "")
        //    {
        //        DataTable TDSLimit = new DataTable();
        //        if (MdlAuto.Accounts == 0)
        //        {
        //            TDSLimit = BL.SelectSupplierMaster(TxtCustCode.Text, "ReceiptTDSLimit", SW.AccountYear(), "", "");

        //        }
        //        else if (MdlAuto.Accounts == 1)
        //        {
        //            TDSLimit = BL.SelectSupplierMaster(TxtCustCode.Text, "PaymentTDSLimit", SW.AccountYear(), "", "");
        //        }
        //        //DataTable TDSLimit = new DataTable();
        //        //TDSLimit = BL.SelectSupplierMaster(TxtCustCode.Text, "ReceiptTDSLimit", SW.AccountYear(), "", "");
        //        Double TDSPer = Convert.ToDouble(TxtTDSPer.Text);
        //        double OverallTDSTotal = Convert.ToDouble(TDSLimit.Rows[0]["TDSLimit"]);
        //        //double CurrentSubTotal = Convert.ToDouble(TxtTotalAmount.Text);
        //        Double TCS = OverallTDSTotal;
        //        Double TDS = Convert.ToDouble(VeTDSLimit);
        //        if (TCS >= TDS)
        //        {
        //            if (Convert.ToString(FlxReceipt[SelectedRow, "Select"]) == "True")
        //            {
        //                if (Convert.ToString(FlxReceipt[SelectedRow, "AmountPaid"]) != "")
        //                {
        //                    Double Amount = Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]);

        //                    Double TDSAmount = ((Amount) * TDSPer) / 100;
        //                    FlxReceipt[SelectedRow, "TDSAmount"] = STCOM.STRndFormatNo(TDSAmount, 2).ToString();

        //                }
        //            }

        //            if (Convert.ToString(FlxReceipt[SelectedRow, "TDSAmount"]) != "")
        //            {
        //                Double Amount1 = Convert.ToDouble(FlxReceipt[SelectedRow, "AmountPaid"]);
        //                Double Amount2 = Convert.ToDouble(FlxReceipt[SelectedRow, "TDSAmount"]);

        //                Double AmountPaid = Amount1 - Amount2;
        //                FlxReceipt[SelectedRow, "AmountPaid"] = STCOM.STRndFormatNo(AmountPaid, 2).ToString();
        //            }
        //        }
        //    }



        //private void FlxReceipt_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        //{
        //    CalTotal();
        //}
    }
}
